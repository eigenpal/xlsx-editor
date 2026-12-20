// The calculation side effects of an edit: the stale flag of design D3 and the calculation
// chain of design D5. Both are part of the transaction that makes them necessary, and neither
// enters the undo history:
//
// - D3: a transaction that changes a value in a workbook that holds a formula cell after the
//   transaction sets `x:calcPr/@fullCalcOnLoad="1"` (`CT_CalcPr`, sml.xsd; default false), so a
//   consumer recalculates. Undo does not clear it, because the engine cannot prove that the cached
//   values are current again.
// - D5: a transaction that adds, removes, or changes a formula drops `/xl/calcChain.xml`, its
//   workbook relationship, and its content type override, so no consumer reads a stale chain.
//   The chain is optional (ECMA-376 Part 1, 18.6). Because the drop is outside the undo
//   history, an undo can put back a workbook relationship part or a content type part that
//   still names the dropped chain. Every transaction therefore also drops a chain
//   relationship or override whose part is gone (`withoutDanglingCalcChain`).

import type { Element, Node, XmlPart } from '../package/tree.ts';
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  partOf,
  relationshipsOf,
  relsPartName,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { asciiFold, normalizePartName } from '@eigenpal/ooxml-core';
import { NS, REL } from '../package/namespaces.ts';
import { attr, boolAttr, child } from '../package/query.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cellHasFormula } from '../workbook/cell-formula.ts';
import { IdSource, plainAttr, smlElement, withAttr, withChild } from './tree-edit.ts';
import { countWork } from '../work-probe.ts';
import { carryFact, changedOutsideRows, derivedFact, type RowFactRule } from './row-facts.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * A caller's count of the list slots that a read reads, for its own work probe: the history
 * charge counts the rows that its stale check compares (`history-effects.ts`).
 */
export type SlotCount = (slots: number) => void;

/**
 * Whether a typed cell of a row holds a formula, also in a cell nested in it
 * ({@link cellOrNestedHasFormula}). It reads only the typed cells of the row: an edit cannot
 * change a row-level `mc:AlternateContent` or a generic `x:c`. `count` gets the children of the
 * row, and three reads of the children of each cell: no more than the cell rule reads.
 */
export function rowHasFormula(row: Element | null | undefined, count?: SlotCount): boolean {
  if (!row) return false;
  count?.(row.children.length);
  for (const n of row.children) {
    if (n.type !== 'element' || n.kind !== 'cell') continue;
    count?.(3 * n.children.length);
    if (cellOrNestedHasFormula(n)) return true;
  }
  return false;
}

/**
 * Whether two nodes have the same name, attributes in any order, and the same content. `count`
 * gets, for each pair of elements that it compares, the attribute pairs and the children.
 */
export function sameNode(a: Node, b: Node, count?: SlotCount): boolean {
  if (a === b) return true;
  if (a.type !== b.type) return false;
  if (a.type === 'text' || b.type === 'text')
    return a.type === 'text' && b.type === 'text' && a.value === b.value;
  if (a.type !== 'element' || b.type !== 'element') return false;
  if (a.ns !== b.ns || a.local !== b.local || a.attrs.length !== b.attrs.length) return false;
  count?.(a.attrs.length * (b.attrs.length + 1) + 2 * a.children.length);
  for (const x of a.attrs)
    if (!b.attrs.some((y) => y.ns === x.ns && y.local === x.local && y.value === x.value))
      return false;
  if (a.children.length !== b.children.length) return false;
  for (let i = 0; i < a.children.length; i += 1)
    if (!sameNode(a.children[i]!, b.children[i]!, count)) return false;
  return true;
}

/**
 * The cells of a row that hold content other than a cell format, in order: a cell with only
 * `@r` and `@s` holds no value and no formula, so it is left out.
 */
function contentCells(row: Element | null | undefined, count?: SlotCount): Element[] {
  const out: Element[] = [];
  count?.(row?.children.length ?? 0);
  for (const n of row?.children ?? []) {
    if (n.type !== 'element' || n.kind !== 'cell') continue;
    count?.(n.attrs.length);
    if (
      n.children.length > 0 ||
      n.attrs.some((a) => a.ns !== '' || (a.local !== 'r' && a.local !== 's'))
    )
      out.push(n);
  }
  return out;
}

/** Whether two cells are equal when their `@s` is ignored. */
function sameContent(a: Element, b: Element, count?: SlotCount): boolean {
  count?.(a.attrs.length + b.attrs.length);
  const strip = (e: Element): Element => ({
    ...e,
    attrs: e.attrs.filter((x) => !(x.ns === '' && x.local === 's')),
  });
  return sameNode(strip(a), strip(b), count);
}

/**
 * What replacing row `before` with row `after` changes for design D3 and D5: `value` when a
 * cell value or formula differs, and `formula` when that change can touch a formula. A change
 * of cell formats, row properties, or empty formatted cells changes neither, so the undo of a
 * format edit neither marks the workbook stale nor drops the calculation chain.
 */
export function rowChange(
  before: Element | null | undefined,
  after: Element | null | undefined,
  count?: SlotCount
): { readonly value: boolean; readonly formula: boolean } {
  const a = contentCells(before, count);
  const b = contentCells(after, count);
  let same = a.length === b.length;
  for (let i = 0; same && i < a.length; i += 1) same = sameContent(a[i]!, b[i]!, count);
  if (same) return { value: false, formula: false };
  return {
    value: true,
    formula: rowHasFormula(before, count) || rowHasFormula(after, count),
  };
}

/**
 * What a part revision holds of formula cells, by the rule of {@link partHasFormula}.
 *
 * - Exact: `rows` typed `x:row` children of the first `x:sheetData` hold a formula cell in their
 *   subtree, and `outside` says whether the rest of the tree holds one.
 * - Inexact: the tree holds a formula cell. The scan stopped at the first one, so the count is
 *   unknown.
 */
export type FormulaFact =
  | { readonly exact: true; readonly rows: number; readonly outside: boolean }
  | { readonly exact: false };

const NO_FORMULA: FormulaFact = Object.freeze({ exact: true, rows: 0, outside: false });
const SOME_FORMULA: FormulaFact = Object.freeze({ exact: false });

const formulaParts = new WeakMap<XmlPart, FormulaFact>();

/**
 * How the formula fact derives from a row delta (`row-facts.ts`). The rows of the cell table
 * partition its cells (Part 1, 18.3.1.73 and 18.3.1.80), so the count of rows with a formula
 * changes by the rows that the delta replaces, and the rest of the tree stays as it was.
 *
 * - The first scan of a revision with no cached fact stops at the first formula cell, as before.
 *   It gives an inexact fact, or an exact fact with no formula.
 * - A step reads only the changed rows, before and after, with the scan rule, and any other
 *   child of the root that changed. An exact fact stays exact. An inexact fact stays true
 *   while the delta removes no formula, or adds one.
 * - A delta that removes a formula from an inexact fact cannot prove an answer, so the owner
 *   scans the whole part once and counts every row. The fact is exact from then on.
 *
 * @internal Exported for the derivation tests.
 */
export const FORMULA_FACT_RULE: RowFactRule<FormulaFact> = {
  name: 'formula',
  build(part, reason) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('formulaScans');
    if (reason === 'unproven') return countedFormulaFact(part.root);
    return treeHasFormula(part.root, false) ? SOME_FORMULA : NO_FORMULA;
  },
  step(previous, delta, next) {
    // The delta covers the rows only. Another child of the root that changed, such as an
    // `x:dimension` that a write widened, keeps the fact only when it holds no formula cell
    // before and after.
    const outside = changedOutsideRows(delta.previous, next);
    if (!outside) return undefined;
    for (const [before, after] of outside)
      if (childHasFormula(next.root, before) || childHasFormula(next.root, after)) return undefined;
    let removed = 0;
    let added = 0;
    for (const c of delta.changes) {
      if (c.before && treeHasFormula(c.before, false)) removed += 1;
      if (c.after && treeHasFormula(c.after, false)) added += 1;
    }
    if (!previous.exact) return removed === 0 || added > 0 ? previous : undefined;
    const rows = previous.rows - removed + added;
    if (rows < 0) return undefined;
    if (rows === previous.rows) return previous;
    return { exact: true, rows, outside: previous.outside };
  },
};

/**
 * Whether one child of a root holds a formula cell by the scan rule, read as the scan reads it
 * from the root: a child `x:c` is a cell.
 */
const childHasFormula = (root: Element, n: Node): boolean =>
  n.type === 'element' && treeHasFormula({ ...root, children: [n] }, false);

/**
 * The exact formula fact of a tree: each typed row child of its first `x:sheetData` is read
 * alone, and the rest of the tree is read once, with the row children left out. The answer is
 * that of one scan of the whole tree, because the rule reads the subtree of a row the same way
 * in both.
 */
function countedFormulaFact(root: Element): FormulaFact {
  const sheetData = child(root, 'x:sheetData');
  if (!sheetData) return { exact: true, rows: 0, outside: treeHasFormula(root, false) };
  let rows = 0;
  const other: Node[] = [];
  for (const n of sheetData.children)
    if (n.type === 'element' && n.kind === 'row') {
      if (treeHasFormula(n, false)) rows += 1;
    } else other.push(n);
  const at = root.children.indexOf(sheetData);
  const rest: Element = {
    ...root,
    children: root.children.map((n, i) => (i === at ? { ...sheetData, children: other } : n)),
  };
  return { exact: true, rows, outside: treeHasFormula(rest, false) };
}

/**
 * Whether a parsed sheet part holds a formula cell: an `x:f` inside an `x:c` (`CT_Cell`, Part 1,
 * 18.3.1.4) in its tree, whatever its root element. `sheetMayHoldFormula` counts a root in
 * another namespace before it calls this scan. The stale flag reads it for each
 * parsed sheet part, and counts a sheet part that the reader keeps as bytes as one with formulas.
 *
 * The scan covers the cells that the sheet index skips: rows and cells inside
 * `mc:AlternateContent` (every branch), an `x:f` inside `mc:AlternateContent` in a cell, and an
 * `x:c` that the typed tree keeps generic. A cell counts when it has an `x:f` child, or an `x:f`
 * below a chain of elements in other namespaces: a branch of `mc:AlternateContent` (nested
 * wrappers included, the rule of {@link cellHasFormula}), or an element that `mc:ProcessContent`
 * can unwrap (ECMA-376 Part 3, 7.3 and 9.2). An `x:f` below another SpreadsheetML element of a
 * cell, such as `x:extLst`, does not count. A cell out of place inside another cell counts too. Rule and validation formulas (`x:formula`, `x:formula1`,
 * `xm:f`) are not in a cell and have no cached value. It reads the nodes that exist, a fixed
 * number of times each, with an explicit stack, so the parser's element count cap bounds it.
 * Cached per part revision. A revision that a write made from a cached one reads only the rows
 * that the write changed ({@link FORMULA_FACT_RULE}).
 */
export function partHasFormula(part: XmlPart): boolean {
  const fact = derivedFact(part, formulaParts, FORMULA_FACT_RULE, undefined);
  return !fact.exact || fact.outside || fact.rows > 0;
}

/**
 * Derives the formula fact of a part that a write has just made, while its row delta reaches
 * the previous revision (`carryFact`). It builds nothing.
 */
export function carryFormulaFact(part: XmlPart): void {
  carryFact(part, formulaParts, FORMULA_FACT_RULE);
}

/**
 * Whether a cell holds a formula, or a cell out of place inside it holds one: the rule of
 * {@link partHasFormula} for one cell. The calculation chain drop reads it to err to the safe
 * side: an edit or a clear keeps a cell out of place as other content, so the chain can drop for
 * a formula that stays.
 */
export function cellOrNestedHasFormula(cell: Element): boolean {
  // A cell with no child that can hold a formula needs no stack: its direct `x:f` answers.
  if (!cell.children.some(holdsFormula)) return cellHasFormula(cell);
  return treeHasFormula(cell, true);
}

/**
 * Whether a child of a cell can hold a formula below it: a nested `x:c`, or an element in
 * another namespace than SpreadsheetML, which a reader can unwrap (an `mc` element, or one that
 * `mc:ProcessContent` names; ECMA-376 Part 3, 7.3, 7.5 and 9.2 to 9.4). The scan cannot tell an
 * element that a reader ignores from one that it unwraps, so it counts both: a stale flag that a
 * consumer did not need costs one recalculation.
 */
const holdsFormula = (n: Node): boolean =>
  n.type === 'element' &&
  (n.ns === NS.x ? n.local === 'c' : n.children.some((k) => k.type === 'element'));

/**
 * The one pass of the scan. Each `x:c` counts by {@link readCell}. Inside a cell it goes down
 * only into a nested `x:c` and an element of another namespace ({@link holdsFormula}), and an
 * `x:f` that such an element holds is the formula of the cell. It pushes no element that has no
 * child element, so a value cell costs no stack entry. It uses an explicit stack.
 */
function treeHasFormula(root: Element, inCell: boolean): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('formulaScanElements');
  if (inCell && cellHasFormula(root)) return true;
  // Two stacks: elements outside cells, and elements inside a cell, which go down only into a
  // nested `x:c` and `mc` elements. No entry is allocated for each element.
  const outside: Element[] = inCell ? [] : [root];
  const inside: Element[] = inCell ? [root] : [];
  while (outside.length > 0 || inside.length > 0) {
    const cell = inside.length > 0;
    const el = cell ? inside.pop()! : outside.pop()!;
    for (const n of el.children) {
      if (n.type !== 'element') continue;
      // A value cell has no stack entry. Count the tests here and inside readCell.
      if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('formulaScanElements');
      if (n.ns === NS.x && n.local === 'c') {
        const read = readCell(n);
        if (read === FORMULA) return true;
        if (read === DEEPER) inside.push(n);
      } else if (!cell) {
        if (n.children.length > 0) outside.push(n);
      } else if (n.ns === NS.x) {
        // Below a cell, only a wrapper reaches here: its `x:f` is the formula of the cell.
        if (n.local === 'f') return true;
      } else if (holdsFormula(n)) inside.push(n);
    }
  }
  return false;
}

const NONE = 0;
const FORMULA = 1;
const DEEPER = 2;

/**
 * One pass over the children of a cell: {@link FORMULA} for a direct `x:f`; {@link DEEPER} when
 * a child can hold a formula below it ({@link holdsFormula}); else {@link NONE}. A value cell
 * costs one read of its children. Its answer contains the readable formula of
 * {@link cellHasFormula} (an `x:f` in a branch of `mc:AlternateContent`, nested wrappers
 * included), and also a formula in an element of another namespace that a reader can unwrap,
 * which a test table checks.
 */
function readCell(c: Element): typeof NONE | typeof FORMULA | typeof DEEPER {
  let deeper = false;
  for (const k of c.children) {
    if (k.type !== 'element') continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('formulaScanElements');
    if (k.ns === NS.x && k.local === 'f') return FORMULA;
    if (!deeper && holdsFormula(k)) deeper = true;
  }
  return deeper ? DEEPER : NONE;
}

/**
 * The content types of the sheet parts whose root holds no cells: a chartsheet (Chartsheet Part,
 * Part 1, 12.3.2) and a dialog sheet (Dialogsheet Part, Part 1, 12.3.7).
 */
const CELL_FREE_SHEETS = new Set(
  [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml',
  ].map(asciiFold)
);

/**
 * Whether a sheet part can hold a formula cell. A parsed part is scanned. The reader keeps a
 * sheet part that the engine does not model (a macro sheet) as unread bytes, so the engine
 * cannot see its cells: such a part counts as one with a formula, unless its content type holds
 * no cells or is not XML. A chartsheet or a dialog sheet never counts, parsed or not. A stale
 * flag that a consumer did not need costs one recalculation; a missing one keeps old cached
 * values.
 */
export function sheetPartMayHoldFormula(pkg: XlsxPackage, partName: string | undefined): boolean {
  const part = partOf(pkg, partName);
  if (!part || !partName) return false;
  const type = contentTypeOf(pkg, partName);
  // A content type can carry parameters after `;`: the media type alone decides.
  const folded = type === undefined ? undefined : asciiFold(type.split(';')[0]!.trim());
  // A part that is not XML (an image that a hostile `x:sheet` names) holds no cells.
  if (folded !== undefined && (CELL_FREE_SHEETS.has(folded) || !folded.endsWith('xml')))
    return false;
  return part.kind !== 'xml' || sheetMayHoldFormula(part.xml);
}

/**
 * Whether a parsed sheet part can hold a formula cell: {@link partHasFormula}, or a root in
 * another namespace than the Transitional SpreadsheetML namespace (a Strict root), whose cells
 * the scan does not read. The stale flag and the stale notice both read it.
 */
export function sheetMayHoldFormula(part: XmlPart): boolean {
  return part.root.ns !== NS.x || partHasFormula(part);
}

/**
 * Whether any sheet part that `x:sheets` names holds a formula cell (design D3). Every sheet
 * counts, not only worksheets: a macro sheet holds formula cells too.
 */
export function workbookHasFormula(pkg: XlsxPackage): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('workbookFormulaChecks');
  const index = workbookIndex(pkg);
  if (!index) return false;
  for (const sheet of index.sheets) if (sheetPartMayHoldFormula(pkg, sheet.partName)) return true;
  return false;
}

/** The children of `x:workbook` that come before `x:calcPr` (`CT_Workbook`, Part 1, 18.2.27). */
const BEFORE_CALC_PR = new Set([
  'fileVersion',
  'fileSharing',
  'workbookPr',
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
]);

/** The children of `x:worksheet` that come before `x:sheetCalcPr` (`CT_Worksheet`, 18.3.1.99). */
export const BEFORE_SHEET_CALC_PR: ReadonlySet<string> = new Set([
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
]);

/** The children of `x:workbook` that come before `x:calcPr`, for the part checks. */
export const BEFORE_WORKBOOK_CALC_PR: ReadonlySet<string> = BEFORE_CALC_PR;

/**
 * Whether a child of a part root is a SpreadsheetML element named in `names`, or holds one below
 * a chain of elements in other namespaces, which a reader can unwrap into a child of the root.
 */
function holdsOneOf(el: Element, names: ReadonlySet<string>): boolean {
  return classify(el, names).before;
}

/**
 * What a child of a part root is, or holds below elements of other namespaces: an element named
 * in `before`, and another SpreadsheetML element (one that comes after a property in its schema
 * sequence, or one that no sequence lists). It goes down only into elements of other namespaces.
 */
function classify(
  el: Element,
  before: ReadonlySet<string>,
  property?: string
): { before: boolean; after: boolean } {
  const out = { before: false, after: false };
  const note = (n: Element) => {
    if (before.has(n.local)) out.before = true;
    else if (n.local !== property) out.after = true;
  };
  if (el.ns === NS.x) {
    note(el);
    return out;
  }
  const stack: Element[] = [el];
  while (stack.length > 0) {
    const e = stack.pop()!;
    for (const n of e.children) {
      if (n.type !== 'element') continue;
      if (n.ns === NS.x) note(n);
      else stack.push(n);
    }
  }
  return out;
}

/**
 * Whether the direct `local` property of a part root has no certain schema position: a child
 * after it is, or holds below elements of other namespaces, an element of `before`, or a child
 * before it holds such a later SpreadsheetML element. A reader that unwraps those holders
 * (ECMA-376 Part 3, 7.3 and 9.2) reads the property out of its sequence (`CT_Workbook`,
 * `CT_Worksheet`). False when the root has no direct property.
 */
export function propertyOutOfOrder(
  root: Element,
  local: 'calcPr' | 'sheetCalcPr',
  before: ReadonlySet<string>
): boolean {
  const at = root.children.findIndex(
    (n) => n.type === 'element' && n.ns === NS.x && n.local === local
  );
  if (at < 0) return false;
  for (let i = 0; i < root.children.length; i += 1) {
    const n = root.children[i]!;
    if (i === at || n.type !== 'element') continue;
    const c = classify(n, before, local);
    if (i > at ? c.before : c.after) return true;
  }
  return false;
}

/**
 * The package with `x:calcPr/@fullCalcOnLoad="1"`, or undefined when it is already set or the
 * package has no workbook part. A new `x:calcPr` goes in its schema position.
 */
export function withFullCalcOnLoad(pkg: XlsxPackage): XlsxPackage | undefined {
  const index = workbookIndex(pkg);
  const part = xmlPartOf(pkg, index?.mainPart);
  if (!index || !part) return undefined;
  const xml = withFullCalcOnLoadPart(part);
  if (!xml) return undefined;
  const parts = new Map(pkg.parts);
  parts.set(part.partName, { kind: 'xml', partName: part.partName, xml });
  return { parts };
}

/**
 * The places of a child of a part root that sml.xsd allows at most once: `x:calcPr` or
 * `x:sheets` of a workbook (`CT_Workbook`), or `x:sheetCalcPr` of a worksheet (`CT_Worksheet`).
 * `direct`
 * holds the children of the root with that name. `wrapped` counts the ones below a chain of
 * elements in other namespaces, which a reader can unwrap into children of the root, or not
 * (ECMA-376 Part 3, 7.3, 7.5 and 9.2 to 9.4). It reads the children of the root other than
 * `x:sheetData`, and goes down only into elements of other namespaces.
 */
export function propertyPlaces(
  root: Element,
  local: 'calcPr' | 'sheetCalcPr' | 'sheets'
): { readonly direct: readonly Element[]; readonly wrapped: number } {
  const direct: Element[] = [];
  let wrapped = 0;
  const stack: Element[] = [];
  for (const n of root.children) {
    if (n.type !== 'element') continue;
    if (n.ns === NS.x) {
      if (n.local === local) direct.push(n);
    } else stack.push(n);
  }
  while (stack.length > 0) {
    const el = stack.pop()!;
    for (const n of el.children) {
      if (n.type !== 'element') continue;
      if (n.ns !== NS.x) stack.push(n);
      else if (n.local === local) wrapped += 1;
    }
  }
  return { direct, wrapped };
}

/**
 * The workbook part `part` with `x:calcPr/@fullCalcOnLoad="1"` (`CT_CalcPr`, Part 1, 18.2.2), or
 * undefined when it is already set: the same edit as {@link withFullCalcOnLoad}, on the part
 * alone. The history charge makes the copy that an undo or a redo makes (`history-charge.ts`).
 */
export function withFullCalcOnLoadPart(part: XmlPart, count?: SlotCount): XmlPart | undefined {
  count?.(part.root.children.length);
  const calcPr = child(part.root, 'x:calcPr');
  if (calcPr) count?.(calcPr.attrs.length);
  if (boolAttr(calcPr, 'fullCalcOnLoad') === true) return undefined;
  // Find the insertion or replacement index and copy the child list. withAttr also searches
  // and copies the existing attribute list after the flag check.
  count?.(2 * part.root.children.length);
  if (calcPr) count?.(2 * calcPr.attrs.length);
  const ids = new IdSource(part);
  let root: Element;
  if (calcPr) {
    const at = part.root.children.indexOf(calcPr);
    root = withChild(part.root, at, withAttr(calcPr, 'fullCalcOnLoad', '1'));
  } else {
    let at = 0;
    // After the last child that is, or holds below elements of other namespaces, an element
    // that comes before `x:calcPr`: a reader can unwrap such a holder (Part 3, 7.3 and 9.2).
    part.root.children.forEach((n, i) => {
      if (n.type === 'element' && holdsOneOf(n, BEFORE_CALC_PR)) at = i + 1;
    });
    const el = smlElement(ids, 'calcPr', 'workbook', [plainAttr('fullCalcOnLoad', '1')]);
    root = withChild(part.root, at, el, true);
  }
  return { partName: part.partName, root, nextId: ids.next };
}

/**
 * The package without the calculation chain: the part, the workbook relationship to it, and its
 * content type override. Undefined when the package has none of them.
 */
export function withoutCalcChain(pkg: XlsxPackage): XlsxPackage | undefined {
  const index = workbookIndex(pkg);
  if (!index) return undefined;
  const rels = relationshipsOf(pkg, index.mainPart).filter(
    (r) => r.type === REL.calcChain && !r.external
  );
  const targets = new Set(rels.flatMap((r) => (r.target ? [asciiFold(r.target)] : [])));
  targets.add(asciiFold('/xl/calcChain.xml'));
  const parts = new Map(pkg.parts);
  let changed = false;
  for (const name of pkg.parts.keys())
    if (targets.has(asciiFold(name))) {
      parts.delete(name);
      changed = true;
    }
  const relsName = relsPartName(index.mainPart);
  const relsPart = xmlPartOf(pkg, relsName);
  if (relsPart && rels.length > 0) {
    const ids = new Set(rels.map((r) => r.id));
    const root = {
      ...relsPart.root,
      children: relsPart.root.children.filter(
        (n) =>
          !(
            n.type === 'element' &&
            n.ns === NS.rel &&
            n.local === 'Relationship' &&
            ids.has(attr(n, 'Id') ?? '') &&
            attr(n, 'Type') === REL.calcChain
          )
      ),
    };
    parts.set(relsPart.partName, {
      kind: 'xml',
      partName: relsPart.partName,
      xml: { ...relsPart, root },
    });
    changed = true;
  }
  const ct = xmlPartOf(pkg, CONTENT_TYPES_PART);
  if (ct) {
    const kept = ct.root.children.filter((n) => {
      if (n.type !== 'element' || n.ns !== NS.ct || n.local !== 'Override') return true;
      const norm = normalizePartName(attr(n, 'PartName') ?? '');
      return !(norm.ok && targets.has(asciiFold(norm.partName)));
    });
    if (kept.length !== ct.root.children.length) {
      parts.set(ct.partName, {
        kind: 'xml',
        partName: ct.partName,
        xml: { ...ct, root: { ...ct.root, children: kept } },
      });
      changed = true;
    }
  }
  return changed ? { parts } : undefined;
}

/**
 * The package without a calculation chain relationship or override whose part is gone, or
 * undefined when the chain part is present or nothing names a missing chain. An undo of an edit
 * that dropped the chain can put such an entry back, because the drop is not in the history.
 */
export function withoutDanglingCalcChain(pkg: XlsxPackage): XlsxPackage | undefined {
  const index = workbookIndex(pkg);
  if (!index) return undefined;
  if (partOf(pkg, '/xl/calcChain.xml')) return undefined;
  for (const r of relationshipsOf(pkg, index.mainPart))
    if (r.type === REL.calcChain && !r.external && r.target && partOf(pkg, r.target))
      return undefined;
  return withoutCalcChain(pkg);
}
