// The references that a table edit would change (change `workbook-table-editing`, task 2.1). The
// edits of 2.1 rewrite no reference, so any formula that names what an edit changes refuses the
// edit with `table-reference`, before any write. It reads and writes nothing.
//
// What can name a table, by ECMA-376 Part 1:
// - A structured reference `Sales[Qty]`, or `[@Qty]` without a table name inside the table, and
//   a table name alone, in formula text (18.17.2.5, names; the table name is
//   `x:table/@displayName`, 18.5.1.2, and a column name `x:tableColumn/@name`, 18.5.1.3).
// - Formula text is in cell formulas (`x:f`, 18.3.1.40; a shared formula keeps its text in its
//   master), defined names (`x:definedName`, 18.2.5), conditional formatting rules
//   (`x:cfRule/x:formula`, 18.3.1.10 and 18.3.1.43), data validations (`x:formula1`,
//   `x:formula2`, 18.3.1.44 and 18.3.1.45), hyperlink locations (`x:hyperlink/@location`,
//   18.3.1.47), extension lists of a worksheet, the calculated column and totals row formulas of
//   every table (`CT_TableFormula`, 18.5.1.1 and 18.5.1.6), and chart formulas (`c:f`, 21.2.2.65,
//   in a Chart part, 14.2.1).
// - A pivot cache names its source table or range in `x:worksheetSource` (`@name`, `@sheet`,
//   `@ref`; 18.10.1.95), in a Pivot Table Cache Definition part (12.3.12).
//
// Markup Compatibility (ECMA-376 Part 3: `mc:AlternateContent`, 7.5; `mc:ProcessContent`, 7.3)
// can wrap any of these carriers. A consumer can read any branch, so the check reads every
// branch of the defined names, of the worksheet content outside the cells, and of a table part
// that the index does not list (`formula-carriers.ts`), and tests each formula as a plain one.
// It reads each pivot cache source in such content too (`wrapped-content.ts`).
//
// Where a formula is decides what a structured reference without a table name names: inside a
// table it names that table, and outside one it names no table (`Where`). So a resize that moves
// a formula cell into or out of the table range (`x:table/@ref`, `ST_Ref`, 18.5.1.2) changes
// what `[@Qty]` or `[[#This Row],[Qty]]` in it names, although no column changes, and it refuses.
// A `#This Row` item of a reference with the table name names the table row of the formula row,
// on any worksheet, so a resize or an append that adds or removes that row refuses too. A formula
// with `@ref` (18.3.1.40: the master of a shared formula, an array formula or a data table)
// applies to every cell of that range, so the check tests its text for each cell of the range
// that the edit moves. A shared master is the exception: it counts at its own cell, because only
// the followers of its group take its text, and a cell of the range with its own formula does
// not. A shared formula follower (`@t="shared"` and `@si` with no `@ref`) takes
// the text of its master ("the master formula shall override", 18.3.1.40), so the check reads
// the text of every master of its group in any branch where the follower is, for a follower that
// the edit moves or that is inside the edited table (a follower there reads `[@Qty]` of a master
// outside it as a column of that table). It refuses a follower that moves and has no master; a
// follower with no master that stays is checked with its own text.
//
// Every `x:f` of a cell counts: a direct one, one in `mc:AlternateContent` (Part 3, 7.5), and one
// in an element of an ignorable namespace that `mc:ProcessContent` (Part 3, 7.3) can unwrap. Which
// branch or wrapper a consumer reads depends on its configuration (Part 3, 9.2 and 9.3), so each
// is read as a plain formula. A sheet whose formulas only such content holds is read too.
//
// A carrier holds text only in the schema. When Markup Compatibility puts an element in it, each
// text that a reader can take from it counts (`carrier-text.ts`), and a carrier with more readings
// than the limit refuses as text that the check cannot read.
//
// A rule, a validation or a hyperlink applies to the cells of its container's `@sqref`
// (`ST_Sqref`, 18.18.76) or `@ref`, so a resize or an append that moves one of those cells or rows
// into or out of the table changes what `[@Qty]` or a `#This Row` item in it names, as for a cell
// formula. A container whose range does not read, or a formula with no such container (an
// extension list), counts as one that the edit moves.
//
// Text: formula text in SpreadsheetML is `ST_Formula` (18.18.35), a restriction of `ST_Xstring`
// (22.9.2.19), and `x:hyperlink/@location` and `x:cfvo/@val` (`CT_Cfvo`, 18.3.1.11) are
// `ST_Xstring`, so the check decodes each `_xHHHH_` escape once before it reads a SpreadsheetML
// carrier. A formula in another namespace (an extension) is read both as written and decoded.
// The value of each `x:cfvo` counts as formula text: for `@type="formula"` (`ST_CfvoType`,
// 18.18.13) it is one, and a number names no table.
//
// The check also refuses what it cannot prove: formula text that it cannot read and that holds
// the table name or a `[`, a call of `INDIRECT`, whose text argument can name the table, a
// structured reference whose column part it cannot read, a chart or pivot cache part that does
// not read, a sheet whose index has a problem, a table part that the index does not read, and,
// for an edit that removes the table or columns, a slicer cache part, which binds a table by its
// id. A rename also refuses a reference to the new name: a reference that names nothing now
// would name the table after the edit. For the same reason, a resize that adds columns refuses a
// reference to the table that names an added column, and `createTable` refuses a reference to
// the new table name, a structured reference without a table name in a cell of the new range,
// and one whose place the check cannot tell (a rule, a validation, an extension, a defined name
// or a chart): each names nothing now and would name the new table after the edit.
//
// Work: it reads the formulas that exist. A worksheet with no formula cell skips its cells
// (`sheetMayHoldFormula`); otherwise it visits the cells that the sheet index holds. Text that
// holds neither a table name, nor `[`, nor `INDIRECT` cannot name the table and is not
// tokenized unless a pivot source needs the range of a defined name. A chart part is parsed once
// for each part object, inside the XML reader limits.
// This scan runs only for a table edit that changes or adds a name, a column or the table range,
// never for a value edit.

import { asciiFold } from '@eigenpal/ooxml-core';
import { XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import { tokenizeFormula, type RefAxis } from '../formula/tokenizer.ts';
import {
  contentTypeOf,
  decodeXml,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { attr } from '../package/query.ts';
import { parseXmlPart, type Element, type XmlPart } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { cacheDefinitionOf, sourceSheetState } from '../pivot/pivot-cache.ts';
import { a1Box } from '../pivot/pivot-lexical.ts';
import { PIVOT_CONTENT_TYPES } from '../pivot/pivot-parts.ts';
import { sheetMayHoldFormula } from '../store/calc.ts';
import type { OpRejection } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { rangesMeet, tablePartPlace, tableRange as refBox } from '../workbook/table-definition.ts';
import { tableContentTypeTest } from '../workbook/table-types.ts';
import { formulaHoldsElement, sharedKeyOf } from '../workbook/shared-index.ts';
import type { StoredTableFormula } from '../workbook/table-types.ts';
import { carrierReadings } from './carrier-text.ts';
import { carriers } from './formula-carriers.ts';
import { partRoot, wrappedSources } from './wrapped-content.ts';
import { workbookTables, type TableRange } from '../workbook/table-index.ts';
import { sheetNameKey, workbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { unlistedTableProblem } from './resolve.ts';
import { itemNames, structuredItems, type SpecItem } from './structured-spec.ts';
import type { ReferenceSubject, TableChange } from './table-op-types.ts';
import { cellText } from './validate-range.ts';
import { countValidationWork } from './validate-work.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`validate-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The largest chart part that the scan parses, in bytes, and the most elements in it. */
const MAX_CHART_BYTES = 16 * 1024 * 1024;
const MAX_CHART_ELEMENTS = 1_000_000;

const fold = (s: string): string => s.toUpperCase();

/**
 * Where a formula is: inside the table (`this`), where a reference without a table name means
 * another table or none (`other`), or where the scan cannot tell (`unknown`).
 */
type Where = 'this' | 'other' | 'unknown';

/**
 * What a resize or an append changes for a formula: a cell that it applies to moves into or out of
 * the table range on the table sheet (`cell`), or a row that it applies to moves into or out of
 * the rows of the table on any sheet (`row`).
 */
interface Moved {
  readonly cell: boolean;
  readonly row: boolean;
}

/** What the change affects, prepared once for a scan. */
interface Target {
  readonly change: TableChange;
  /** The names that a reference to the table can use now, and the new name of a rename. */
  readonly names: readonly string[];
  /** The folded column names, in column order. */
  readonly columns: readonly string[];
  /** The positions of the columns that a resize removes. */
  readonly removed: ReadonlySet<number>;
  /** The old and the new name of a renamed column, folded. */
  readonly columnNames: readonly string[];
  /** The names of the columns that a resize adds, folded. */
  readonly added: readonly string[];
  /** The range of the table after a resize. */
  readonly range?: TableRange;
}

function targetOf(info: ReferenceSubject['info'], change: TableChange): Target {
  const names = [fold(info.displayName)];
  if (info.name !== undefined && !names.includes(fold(info.name))) names.push(fold(info.name));
  if (change.kind === 'rename' && !names.includes(fold(change.to))) names.push(fold(change.to));
  const columns = info.columns.map((c) => fold(c.name));
  const removed = new Set<number>();
  const columnNames: string[] = [];
  if (change.kind === 'columns')
    info.columns.forEach((c, i) => {
      if (c.id !== undefined && change.removed.includes(c.id)) removed.add(i);
    });
  if (change.kind === 'column-name') {
    const c = info.columns.find((x) => x.id === change.column);
    if (c) columnNames.push(fold(c.name));
    columnNames.push(fold(change.to));
  }
  return {
    change,
    names,
    columns,
    removed,
    columnNames,
    added: change.kind === 'columns' ? (change.added ?? []).map(fold) : [],
    ...(change.kind === 'columns' && change.range ? { range: change.range } : {}),
  };
}

/** The positions of the columns that an item name can name, padded or not (`itemNames`). */
function positionsOf(t: Target, name: string, padded: string | undefined): number[] {
  const out: number[] = [];
  for (const n of itemNames(name, padded)) {
    const at = t.columns.indexOf(fold(n));
    if (at >= 0 && !out.includes(at)) out.push(at);
  }
  return out;
}

/** Whether the column part of a reference to the table names what the change affects. */
function columnsAffected(items: readonly SpecItem[], t: Target): boolean {
  const { change } = t;
  if (change.kind === 'remove' || change.kind === 'create') return true;
  if (change.kind === 'rename') return false;
  const named = items.filter((i) => i.kind !== 'special');
  if (change.kind === 'columns') {
    // A column that a wider range adds: a reference to its name names nothing now.
    const adds = (name: string, padded: string | undefined) =>
      itemNames(name, padded).some((n) => t.added.includes(fold(n)));
    for (const i of named)
      if (
        (i.kind === 'column' && adds(i.name, i.padded)) ||
        (i.kind === 'range' && (adds(i.from, i.fromPadded) || adds(i.to, i.toPadded)))
      )
        return true;
    // A reference without a column names the whole width, which a removed column changes. A
    // resize that removes no column changes only the rows, which such a reference follows.
    if (named.length === 0) return t.removed.size > 0;
    for (const i of named) {
      if (i.kind === 'column') {
        // A padded name can name either column (`structured-spec.ts`): both count.
        if (positionsOf(t, i.name, i.padded).some((at) => t.removed.has(at))) return true;
      } else if (i.kind === 'range') {
        const from = positionsOf(t, i.from, i.fromPadded);
        const to = positionsOf(t, i.to, i.toPadded);
        if (from.length === 0 || to.length === 0) return true;
        for (const a of from)
          for (const b of to)
            for (let k = Math.min(a, b); k <= Math.max(a, b); k += 1)
              if (t.removed.has(k)) return true;
      }
    }
    return false;
  }
  for (const i of named) {
    const ends =
      i.kind === 'column'
        ? itemNames(i.name, i.padded)
        : i.kind === 'range'
          ? [...itemNames(i.from, i.fromPadded), ...itemNames(i.to, i.toPadded)]
          : [];
    if (ends.some((e) => t.columnNames.includes(fold(e)))) return true;
  }
  return false;
}

/** Why a formula text names what the change affects, or undefined. */
function formulaHit(text: string, where: Where, t: Target, moved?: Moved): string | undefined {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceFormulas');
  const folded = fold(text);
  if (
    !t.names.some((n) => folded.includes(n)) &&
    !text.includes('[') &&
    !folded.includes('INDIRECT')
  )
    return undefined;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceTokenized');
  const read = tokenizeFormula(text);
  if (!read.ok) return `the formula does not read (${read.problem})`;
  for (const token of read.tokens) {
    if (token.kind === 'function' && fold(token.text) === 'INDIRECT')
      return 'an INDIRECT call can name the table in its text';
    if (token.kind === 'name' && !token.sheet && t.names.includes(fold(token.text))) {
      if (t.change.kind !== 'column-name') return `the formula names ${token.text}`;
      continue;
    }
    if (token.kind !== 'structured') continue;
    const open = token.text.indexOf('[');
    const table = token.text.slice(0, open);
    const qualified = table.length > 0;
    // A cell that the resize moves into or out of the table: a reference without a table name
    // in it names this table on one side of the edit and no table on the other.
    if (!qualified && moved?.cell)
      return `the cell moves into or out of the table, so ${token.text} would name another table or none`;
    if (qualified ? !t.names.includes(fold(table)) : where === 'other') continue;
    // A new table: each reference to it, and each one without a table name in its range or
    // where the check cannot tell, names nothing now.
    if (t.change.kind === 'create') return `the formula names ${token.text}`;
    if (t.change.kind === 'rename') {
      if (qualified) return `the formula names ${token.text}`;
      continue;
    }
    const items = structuredItems(token.text.slice(open));
    if (!items) return `the structured reference ${token.text} does not read`;
    if (columnsAffected(items, t)) return `the formula names ${token.text}`;
    if (moved?.row && items.some((i) => i.kind === 'special' && i.name === '#THIS ROW'))
      return `the resize adds or removes the row of ${token.text}`;
  }
  return undefined;
}

/** Why a carrier with more readings than the limit refuses (`carrier-text.ts`). */
const TOO_MANY_READINGS =
  'the formula text is in markup compatibility content with more readings than the check reads';

/**
 * The first reason that one of `texts` names what the change affects, or undefined. Texts that
 * could not be read (`undefined`) refuse.
 */
function firstHit(
  texts: readonly string[] | undefined,
  where: Where,
  t: Target,
  moved?: Moved
): string | undefined {
  if (!texts) return TOO_MANY_READINGS;
  for (const text of texts) {
    const why = formulaHit(text, where, t, moved);
    if (why) return why;
  }
  return undefined;
}

const inRange = (r: TableRange, row: number, col: number): boolean =>
  row >= r[0] && row <= r[2] && col >= r[1] && col <= r[3];

/** The part of `a` that `b` holds, or undefined when they do not meet. */
function meet(a: TableRange, b: TableRange): TableRange | undefined {
  const m: TableRange = [
    Math.max(a[0], b[0]),
    Math.max(a[1], b[1]),
    Math.min(a[2], b[2]),
    Math.min(a[3], b[3]),
  ];
  return m[0] <= m[2] && m[1] <= m[3] ? m : undefined;
}

const holds = (outer: TableRange, inner: TableRange): boolean =>
  inner[0] >= outer[0] && inner[2] <= outer[2] && inner[1] >= outer[1] && inner[3] <= outer[3];

/** A range that spans every column, to compare rows only. */
const rowsOf = (r: TableRange): TableRange => [r[0], 0, r[2], Number.MAX_SAFE_INTEGER];

/** Whether some cell of `box` is in exactly one of `before` and `after`. */
function crosses(box: TableRange, before: TableRange, after: TableRange): boolean {
  const a = meet(box, before);
  const b = meet(box, after);
  return (a !== undefined && !holds(after, a)) || (b !== undefined && !holds(before, b));
}

/**
 * What the edit to the range `after` changes for a formula that applies to `box` (one cell, or
 * the `@ref` range of a master), on the table sheet (`same`) or another sheet.
 */
function movedOf(
  box: TableRange,
  before: TableRange,
  after: TableRange,
  same: boolean
): Moved | undefined {
  const cell = same && crosses(box, before, after);
  const row = crosses(box, rowsOf(before), rowsOf(after));
  return cell || row ? { cell, row } : undefined;
}

/**
 * What the edit to the range `after` changes for a formula of a worksheet outside its cells: the
 * union over the ranges of the `@sqref` (`ST_Sqref`, 18.18.76) or `@ref` of its container. A
 * container with no such range, or one that does not read, counts as moved in both ways.
 */
function containerMoved(
  container: Element | undefined,
  before: TableRange,
  after: TableRange,
  same: boolean
): Moved | undefined {
  const raw = container ? (attr(container, 'sqref') ?? attr(container, 'ref')) : undefined;
  const parts = raw?.trim().split(/\s+/) ?? [];
  let cell = false;
  let row = false;
  for (const part of parts) {
    const box = part === '' ? undefined : refBox(part);
    if (!box) return { cell: same, row: true };
    const m = movedOf(box, before, after, same);
    cell ||= m?.cell ?? false;
    row ||= m?.row ?? false;
  }
  if (parts.length === 0 || parts[0] === '') return { cell: same, row: true };
  return cell || row ? { cell, row } : undefined;
}

/**
 * A shared formula follower to check with the texts of its masters: one that the edit moves, or
 * one inside the edited table, where a reference without a table name names that table.
 */
interface Follower {
  readonly si: string;
  readonly where: Where;
  readonly moved: Moved | undefined;
  readonly subject: string;
  /** The follower's own texts, which count only when its group has no master. */
  readonly own: readonly string[] | undefined;
}

/**
 * Every `x:f` of a cell (`CT_CellFormula`, 18.3.1.40): a direct child, and one inside any element
 * of another namespace at any depth, such as `mc:AlternateContent` or an `mc:ProcessContent`
 * wrapper (Part 3, 7.3, 7.5). `nested` is set when a cell holds another `x:c`. The walk reads each
 * element of the cell once, with an explicit stack.
 */
function cellFormulas(cell: Element): { readonly formulas: Element[]; readonly nested: boolean } {
  const formulas: Element[] = [];
  let nested = false;
  const stack: Element[] = [cell];
  while (stack.length > 0) {
    const el = stack.pop()!;
    for (let i = el.children.length - 1; i >= 0; i -= 1) {
      const n = el.children[i]!;
      if (n.type !== 'element') continue;
      if (n.ns === NS.x) {
        if (n.local === 'f') formulas.push(n);
        else if (n.local === 'c') nested = true;
      } else {
        if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceElements');
        stack.push(n);
      }
    }
  }
  return { formulas, nested };
}

/**
 * Whether a sheet part holds an `x:f` anywhere in its tree. A sheet that the calculation scan
 * reads as one with no formula (`sheetMayHoldFormula`) can still hold one inside an
 * `mc:ProcessContent` wrapper, so the reference scan reads such a sheet once more. Cached for each
 * part object; each element is read once.
 */
const anyFormula = new WeakMap<XmlPart, boolean>();

function holdsAnyFormula(part: XmlPart): boolean {
  const hit = anyFormula.get(part);
  if (hit !== undefined) return hit;
  let found = false;
  const stack: Element[] = [part.root];
  while (stack.length > 0 && !found) {
    const el = stack.pop()!;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceElements');
    for (const n of el.children) {
      if (n.type !== 'element') continue;
      if (n.ns === NS.x && n.local === 'f') {
        found = true;
        break;
      }
      stack.push(n);
    }
  }
  anyFormula.set(part, found);
  return found;
}

/**
 * The texts of a formula carrier, each decoded once (`ST_Formula`, 18.18.35, and `ST_Xstring`,
 * 22.9.2.19): a SpreadsheetML carrier gives its decoded texts, and a carrier in another namespace
 * gives both forms when they differ. `raw` is the text of an attribute carrier; an element
 * carrier gives each of its readings (`carrier-text.ts`), or undefined past the limit.
 */
function carrierTexts(el: Element, raw?: string): readonly string[] | undefined {
  const texts = raw !== undefined ? [raw] : carrierReadings(el);
  if (!texts) return undefined;
  const out: string[] = [];
  for (const text of texts) {
    const decoded = decodeXstring(text);
    if (!out.includes(decoded)) out.push(decoded);
    if (el.ns !== NS.x && decoded !== text && !out.includes(text)) out.push(text);
  }
  return out;
}

/** The container of a table formula in the alternate-form pass (`x:tableColumn`, 18.5.1.3). */
const TABLE_COLUMN: ReadonlySet<string> = new Set(['tableColumn']);
/** The local names of the stored formulas of a table column (18.5.1.1, 18.5.1.6). */
const TABLE_FORMULAS = new Set(['calculatedColumnFormula', 'totalsRowFormula']);

const isSml = (el: Element, local: string): boolean => el.ns === NS.x && el.local === local;

/** The first SpreadsheetML child of `el` named `local`. */
const childElement = (el: Element | undefined, local: string): Element | undefined =>
  el?.children.find((n): n is Element => n.type === 'element' && isSml(n, local));

/** The SpreadsheetML children of `el` named `local`, in order. */
const childElements = (el: Element | undefined, local: string): Element[] =>
  el ? el.children.filter((n): n is Element => n.type === 'element' && isSml(n, local)) : [];

/** The stored formulas of a table part that the table index reads: SpreadsheetML on each level. */
function plainTableFormulas(root: Element): ReadonlySet<Element> {
  const out = new Set<Element>();
  for (const list of root.children) {
    if (list.type !== 'element' || !isSml(list, 'tableColumns')) continue;
    for (const column of list.children) {
      if (column.type !== 'element' || !isSml(column, 'tableColumn')) continue;
      for (const f of column.children)
        if (f.type === 'element' && f.ns === NS.x && TABLE_FORMULAS.has(f.local)) out.add(f);
    }
  }
  return out;
}

/** Each element with the local name `f` under `root`, any namespace, with an explicit stack. */
function formulaElements(root: Element | undefined): Element[] {
  const out: Element[] = [];
  const stack: Element[] = root ? [root] : [];
  while (stack.length > 0) {
    const el = stack.pop()!;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceElements');
    if (el.local === 'f') out.push(el);
    for (const n of el.children) if (n.type === 'element') stack.push(n);
  }
  return out;
}

/** The formula texts of a chart part, read once for each part object, or undefined. */
const chartFormulas = new WeakMap<PackagePart, readonly string[] | null>();

function chartTexts(part: PackagePart): readonly string[] | undefined {
  const hit = chartFormulas.get(part);
  if (hit !== undefined) return hit ?? undefined;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceParts');
  let root: Element | undefined;
  if (part.kind === 'xml') root = part.xml.root;
  else if (part.bytes.byteLength <= Math.min(MAX_CHART_BYTES, XML_HARD_MAX_BYTES)) {
    const tree = parseXmlPart(part.partName, decodeXml(part.bytes), {
      maxBytes: MAX_CHART_BYTES,
      maxElements: MAX_CHART_ELEMENTS,
    });
    if (tree.ok) root = tree.part.root;
  }
  // A formula with more readings than the limit makes the part one that does not read.
  let texts: string[] | null = root ? [] : null;
  for (const f of root ? formulaElements(root) : []) {
    const read = carrierReadings(f);
    if (!read) {
      texts = null;
      break;
    }
    for (const text of read) texts!.push(text);
  }
  chartFormulas.set(part, texts);
  return texts ?? undefined;
}

const isChartType = (type: string | undefined): boolean => {
  const t = type === undefined ? '' : asciiFold(type.trim());
  return t.endsWith('drawingml.chart+xml') || t.endsWith('.chartex+xml');
};
const isSlicerCacheType = (type: string | undefined): boolean =>
  type !== undefined && asciiFold(type.trim()).endsWith('.slicercache+xml');

/** The elements of a worksheet outside its cells that hold formula text (any namespace). */
const SHEET_FORMULAS = new Set(['formula', 'formula1', 'formula2', 'f']);
/**
 * The elements of a worksheet whose attribute holds formula text: `x:hyperlink/@location`
 * (18.3.1.47) and `x:cfvo/@val` (18.3.1.11), both `ST_Xstring`. A null-prototype record.
 */
const TEXT_ATTRIBUTES: Readonly<Record<string, string>> = Object.assign(Object.create(null), {
  hyperlink: 'location',
  cfvo: 'val',
});
/**
 * A pivot source can use a defined name (x:definedName, CT_DefinedName, 18.2.5).
 * A single A1 reference (18.17.2.3.1) can prove that its cells miss the table.
 * A missing or relative axis has no fixed bounds. Keep complex and ambiguous names
 * protected without evaluating the name or following chains of names.
 */
function namedRangeMayMeet(text: string, sheet: string, range: TableRange): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceTokenized');
  const read = tokenizeFormula(text.trim());
  if (!read.ok || read.tokens.length !== 1) return true;
  const token = read.tokens[0]!;
  if (token.kind !== 'reference') return true;
  if (token.sheet) {
    if (token.sheet.book !== undefined || token.sheet.sheets.length !== 1) return true;
    if (sheetNameKey(token.sheet.sheets[0]!) !== sheet) return false;
  }
  const meets = (a: RefAxis | undefined, b: RefAxis | undefined, lo: number, hi: number) =>
    !a?.absolute ||
    !b?.absolute ||
    (Math.min(a.index, b.index) <= hi && Math.max(a.index, b.index) >= lo);
  const { from, to = from } = token;
  return meets(from.row, to.row, range[0], range[2]) && meets(from.col, to.col, range[1], range[3]);
}

/** The containers that name where such a formula is, and the words for them. */
const SHEET_CONTAINERS = new Set([
  'conditionalFormatting',
  'dataValidation',
  'hyperlink',
  'extLst',
]);
const STICKY = new Set(['extLst']);
const KIND_TEXT: Readonly<Record<string, string>> = {
  conditionalFormatting: 'conditional formatting',
  dataValidation: 'data validation',
  hyperlink: 'hyperlink',
};

const refusal = (subject: string, detail: string): OpRejection => ({
  code: 'table-reference',
  detail,
  subject,
});

/**
 * Why `change` to `table` would change a reference that the edit does not rewrite, or
 * undefined. Never throws on file input.
 */
export function tableReferenceRejection(
  pkg: XlsxPackage,
  table: ReferenceSubject,
  change: TableChange
): OpRejection | undefined {
  const t = targetOf(table.info, change);
  const index = workbookIndex(pkg);
  if (!index) return refusal(table.info.displayName, 'the workbook part does not read');
  const range = table.info.range;

  // Defined names, also inside Markup Compatibility content (`formula-carriers.ts`).
  const book = xmlPartOf(pkg, index.mainPart)?.root;
  const definitions = carriers(book, (e) => e.local === 'definedName');
  for (const { el: d } of definitions) {
    const why = firstHit(carrierTexts(d), 'unknown', t);
    if (why) {
      const name = decodeXstring(attr(d, 'name') ?? '');
      return refusal(`defined name ${name}`, why);
    }
  }

  // The stored formulas of every table. A table part that the index does not list (its list is
  // inside Markup Compatibility content), or whose columns depend on such content, is read in
  // full: each `x:calculatedColumnFormula` and `x:totalsRowFormula` in any branch.
  const all = workbookTables(pkg);
  const listed = new Set<string>();
  for (const sheet of all.sheets)
    for (const other of sheet.tables) {
      const part = pkg.parts.get(other.partName);
      if (part && !tablePartPlace(part)?.ambiguous) listed.add(asciiFold(other.partName));
    }
  const isTable = tableContentTypeTest();
  /** The plain table formulas that hold an element, read with their column below. */
  const readByColumn = new Set<Element>();
  /**
   * The tree of each listed table part, read once: a part kept as bytes gives new elements on
   * each read, and both passes below must see the same ones.
   */
  const tableRoots = new Map<string, Element | undefined>();
  const tableRootOf = (partName: string): Element | undefined => {
    if (!tableRoots.has(partName)) {
      const part = pkg.parts.get(partName);
      tableRoots.set(partName, part ? partRoot(part) : undefined);
    }
    return tableRoots.get(partName);
  };
  for (const [partName, part] of pkg.parts) {
    if (listed.has(asciiFold(partName)) || !isTable(contentTypeOf(pkg, partName))) continue;
    const root = partRoot(part);
    if (!root)
      return refusal(partName, 'a table part does not read, so its formulas are not known');
    const formulas = carriers(
      root,
      (e) => e.local === 'calculatedColumnFormula' || e.local === 'totalsRowFormula'
    );
    // Its sheet and rows are not known, so a `#This Row` item counts as one that the edit moves.
    const moved = t.range ? { cell: false, row: true } : undefined;
    for (const { el } of formulas) {
      const why = firstHit(carrierTexts(el), 'unknown', t, moved);
      if (why) return refusal(`table part ${partName}`, `${partName}: ${why}`);
    }
  }
  for (const sheet of all.sheets) {
    const unlisted = unlistedTableProblem(sheet);
    if (unlisted)
      return refusal(
        sheet.sheetPart,
        `a table part is not read (${unlisted.code}), so its formulas are not known`
      );
    for (const other of sheet.tables) {
      const where: Where = other.partName === table.info.partName ? 'this' : 'other';
      const same = sheet.sheetPart === table.sheetPart;
      // The elements of the columns, as the index reads them: the plain `x:tableColumn` children
      // of the plain `x:tableColumns`, in order, and the first formula of each kind.
      const tableRoot = tableRootOf(other.partName);
      const columnEls = childElements(childElement(tableRoot, 'tableColumns'), 'tableColumn');
      for (let i = 0; i < other.columns.length; i += 1) {
        const column = other.columns[i]!;
        const col = other.range[1] + i;
        // A calculated column formula applies to each data row of its column, and a totals row
        // formula to the totals row (18.5.1.1, 18.5.1.6), so the edit moves it as it moves
        // those cells.
        const moves = (rows: readonly [number, number] | undefined) =>
          t.range && rows ? movedOf([rows[0], col, rows[1], col], range, t.range, same) : undefined;
        const forms: [StoredTableFormula | undefined, Element | undefined, Moved | undefined][] = [
          [
            column.calculatedFormula,
            childElement(columnEls[i], 'calculatedColumnFormula'),
            moves(other.dataRows),
          ],
          [
            column.totalsRowFormula,
            childElement(columnEls[i], 'totalsRowFormula'),
            moves(other.totalsRows),
          ],
        ];
        for (const [f, el, moved] of forms) {
          // The index joins the text of every branch of a formula that holds an element into
          // one text, which no reader takes, so such a formula gives its readings instead.
          const held = el !== undefined && formulaHoldsElement(el);
          if (held) readByColumn.add(el);
          const why = held
            ? firstHit(carrierTexts(el), where, t, moved)
            : f
              ? formulaHit(f.text, where, t, moved)
              : undefined;
          if (why)
            return refusal(
              `table ${other.displayName} column ${column.name}`,
              `${other.partName}: ${why}`
            );
        }
      }
    }
  }

  // The stored formulas of each listed table in any other form: an `x:calculatedColumnFormula`
  // or an `x:totalsRowFormula` inside Markup Compatibility content in an `x:tableColumn` or
  // around it is not in the index, and a consumer can read it. Each one counts as a formula of its
  // table. The plain ones (`x:table/x:tableColumns/x:tableColumn/x:...`) were read above.
  for (const sheet of all.sheets)
    for (const other of sheet.tables) {
      const root = tableRootOf(other.partName);
      if (!root)
        return refusal(other.partName, 'a table part does not read, so its formulas are not known');
      const where: Where = other.partName === table.info.partName ? 'this' : 'other';
      const plain = plainTableFormulas(root);
      // A plain formula that holds an element and that the column pass did not read, such as a
      // second formula of one kind in a column, is read here too (`carrier-text.ts`).
      const accept = (e: Element) =>
        TABLE_FORMULAS.has(e.local) &&
        (!plain.has(e) || (formulaHoldsElement(e) && !readByColumn.has(e)));
      // A formula applies to the data rows (`x:calculatedColumnFormula`, 18.5.1.1) or to the
      // totals row (`x:totalsRowFormula`, 18.5.1.6) of its column, whatever wraps it. One inside a
      // plain `x:tableColumn` is in that column; one in a wrapper around the columns is in a
      // column that is not known, so it applies to those rows of every column. One walk finds
      // both: the container of a formula is the nearest `x:tableColumn` at or above it.
      const columnOf = new Map<Element, number>();
      childElements(childElement(root, 'tableColumns'), 'tableColumn').forEach((column, i) => {
        if (i < other.columns.length) columnOf.set(column, i);
      });
      const same = sheet.sheetPart === table.sheetPart;
      for (const { el, container } of carriers(root, accept, TABLE_COLUMN)) {
        const i = container ? columnOf.get(container) : undefined;
        const rows = el.local === 'totalsRowFormula' ? other.totalsRows : other.dataRows;
        const [left, right] =
          i === undefined
            ? [other.range[1], other.range[3]]
            : [other.range[1] + i, other.range[1] + i];
        const moved =
          t.range && rows
            ? movedOf([rows[0], left, rows[1], right], range, t.range, same)
            : undefined;
        const why = firstHit(carrierTexts(el), where, t, moved);
        if (why)
          return refusal(
            `table ${other.displayName}`,
            `${other.partName}: a formula in an alternate form: ${why}`
          );
      }
    }

  // The worksheets: cell formulas, rule and validation formulas, hyperlinks and extensions.
  for (const entry of index.sheets) {
    if (entry.kind !== 'worksheet' || !entry.partName) continue;
    const part = xmlPartOf(pkg, entry.partName);
    if (!part) return refusal(entry.name, `${entry.partName}: the sheet does not read`);
    const root = part.root;
    const same = entry.partName === table.sheetPart;
    const after = t.range;
    if (sheetMayHoldFormula(part) || holdsAnyFormula(part)) {
      const cells = sheetIndex(part);
      if (cells.problems.length > 0)
        return refusal(
          entry.name,
          `${entry.partName}: ${cells.problems[0]!.code}, so a formula can be unread`
        );
      /** The texts of the masters of each shared formula group (`@si`), in any branch. */
      const masters = new Map<string, string[]>();
      const followers: Follower[] = [];
      for (const key of cells.order) {
        if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceCellsVisited');
        const cell = cells.cells.get(key)!;
        const inside = same && inRange(range, cell.row, cell.col);
        const where: Where = inside ? 'this' : 'other';
        const subject = `${entry.name}!${cellText(cell.row, cell.col)}`;
        const { formulas, nested } = cellFormulas(cell.el);
        if (nested) return refusal(subject, 'a cell holds another cell');
        const here: TableRange = [cell.row, cell.col, cell.row, cell.col];
        for (const f of formulas) {
          const texts = carrierTexts(f);
          const ref = attr(f, 'ref');
          const shared = attr(f, 't') === 'shared' && attr(f, 'si') !== undefined;
          // A group matches by the number of `@si` (`sharedIndexKey`). A cell is shared only
          // with `@si` (18.3.1.40), and a shared formula whose `@si` does not read is in no
          // group that the check can prove, so the edit refuses when it moves one.
          const key = shared ? sharedKeyOf(f) : undefined;
          // The cells that the formula applies to: the `@ref` range of an array formula or a
          // data table, else the cell. A shared master counts at its own cell: a cell of its
          // `@ref` range with a formula of its own is not in the group (18.3.1.40), and each
          // member is a follower, checked below where it is. A `@ref` that does not read counts
          // as one that the edit moves.
          const box = ref === undefined || key !== undefined ? here : refBox(ref);
          const moved = after
            ? box
              ? movedOf(box, range, after, same)
              : { cell: same, row: true }
            : undefined;
          if (shared && key === undefined && moved)
            return refusal(subject, 'a shared formula moves, and its group index cannot be read');
          if (key !== undefined && ref !== undefined) {
            const list = masters.get(key) ?? [];
            masters.set(key, list);
            // A master whose texts cannot be read refuses below, before any follower.
            for (const text of texts ?? []) list.push(text);
          } else if (key !== undefined) {
            // A follower's own text is ignored, and the master formula overrides it (18.3.1.40),
            // so the follower is checked with the texts of its masters below.
            followers.push({ si: key, where, moved, subject, own: texts });
            continue;
          }
          const why = firstHit(texts, where, t, moved);
          if (why) return refusal(subject, why);
        }
      }
      // A follower takes the text of a master of its group (18.3.1.40), read where the follower
      // is: a follower inside the edited table reads `[@Qty]` of its master as a column of that
      // table, although the master is outside it.
      for (const f of followers) {
        const texts = masters.get(f.si);
        if (!texts && f.moved)
          return refusal(f.subject, 'a shared formula moves, and the sheet holds no master for it');
        // A follower with no master: how a reader loads it is not stated, so its own text counts.
        if (!texts) {
          const why = firstHit(f.own, f.where, t, f.moved);
          if (why) return refusal(f.subject, why);
          continue;
        }
        // Outside the edited table, the master texts read as they do at the master, which was
        // checked.
        if (!f.moved && f.where !== 'this') continue;
        const why = firstHit(texts, f.where, t, f.moved);
        if (why) return refusal(f.subject, why);
      }
    } else if (typeof __XLSX_SHIPPING__ === 'undefined')
      countValidationWork('referenceSheetsSkipped');

    // Rule and validation formulas, hyperlink locations and the formulas of extensions, also
    // inside Markup Compatibility content. The cells were read above.
    const found = carriers(
      root,
      (e) =>
        SHEET_FORMULAS.has(e.local) ||
        (TEXT_ATTRIBUTES[e.local] !== undefined &&
          attr(e, TEXT_ATTRIBUTES[e.local]!) !== undefined),
      SHEET_CONTAINERS,
      (e) => e.ns === NS.x && e.local === 'sheetData',
      STICKY
    );
    for (const { el, container } of found) {
      const name = TEXT_ATTRIBUTES[el.local];
      const raw = name !== undefined && !SHEET_FORMULAS.has(el.local) ? attr(el, name)! : undefined;
      const moved = after ? containerMoved(container, range, after, same) : undefined;
      const why = firstHit(carrierTexts(el, raw), 'unknown', t, moved);
      if (!why) continue;
      const kind = container?.local;
      if (kind === undefined || kind === 'extLst')
        return refusal(entry.name, `an extension of the sheet: ${why}`);
      const where = attr(container!, 'sqref') ?? attr(container!, 'ref') ?? '?';
      return refusal(`${entry.name}!${where}`, `${KIND_TEXT[kind] ?? kind}: ${why}`);
    }
  }

  // Charts, pivot caches and slicer caches.
  const sheetState = sourceSheetState(pkg, index);
  const tableSheet = index.sheets.find((s) => s.partName === table.sheetPart);
  const key = tableSheet && sheetNameKey(decodeXstring(tableSheet.name));
  // Build this set only for a named source and at most once per edit. Check every
  // possible binding, including sheet-local names and alternate branches.
  let protectedNames: Set<string> | undefined;
  const affectsColumns = (
    name: string | undefined,
    sheet: string | undefined,
    ref: string | undefined
  ) => {
    if (change.kind !== 'columns' && change.kind !== 'column-name') return false;
    if (name !== undefined) {
      if (!protectedNames) {
        protectedNames = new Set();
        for (const { el } of definitions) {
          const texts = carrierTexts(el);
          if (
            !texts?.length ||
            key === undefined ||
            texts.some((text) => namedRangeMayMeet(text, key, range))
          )
            protectedNames.add(fold(decodeXstring(attr(el, 'name') ?? '')));
        }
      }
      if (protectedNames.has(fold(name))) return true;
    }
    // An omitted sheet cannot rule out a range on this worksheet.
    if (sheet === undefined && ref === undefined) return false;
    if (sheet && key !== undefined && sheetNameKey(sheet) !== key) return false;
    const box = a1Box(ref);
    return !box || rangesMeet(box, range);
  };
  for (const [partName, part] of pkg.parts) {
    const type = contentTypeOf(pkg, partName);
    if (isChartType(type)) {
      const texts = chartTexts(part);
      if (!texts) return refusal('a chart', `${partName}: the chart part does not read`);
      for (const text of texts) {
        const why = formulaHit(text, 'unknown', t);
        if (why) return refusal('a chart', `${partName}: ${why}`);
      }
    } else if (
      type !== undefined &&
      asciiFold(type.trim()) === asciiFold(PIVOT_CONTENT_TYPES.cache)
    ) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('referenceParts');
      const read = cacheDefinitionOf(pkg, partName, sheetState);
      if (!read.ok)
        return refusal(
          'a pivot table cache',
          `${partName}: the cache does not read (${read.reason})`
        );
      const source = read.definition.source;
      if (source.name !== undefined && t.names.includes(fold(source.name)))
        return refusal(
          'a pivot table cache',
          `${partName}: the source is the table ${source.name}`
        );
      if (affectsColumns(source.name, source.sheet, source.ref))
        return refusal('a pivot table cache', `${partName}: the source range meets the table`);
      // Check wrapped worksheet sources and each consolidation range the same way.
      const wrapped = wrappedSources(part);
      if (!wrapped) return refusal('a pivot table cache', `${partName}: the cache does not read`);
      for (const other of wrapped) {
        if (other.name !== undefined && t.names.includes(fold(other.name)))
          return refusal(
            'a pivot table cache',
            `${partName}: a source names the table ${other.name}`
          );
        if (affectsColumns(other.name, other.sheet, other.ref))
          return refusal('a pivot table cache', `${partName}: a source range meets the table`);
      }
    } else if ((change.kind === 'remove' || change.kind === 'columns') && isSlicerCacheType(type))
      return refusal('a slicer', `${partName}: a slicer cache can bind the table`);
  }
  return undefined;
}
