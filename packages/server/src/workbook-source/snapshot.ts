/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The pinned snapshot of one store revision (server task 2.2, design section 2, item 1). A
// snapshot reads the package of a `WorkbookDocumentStore` at one revision. It never evaluates a
// formula and never imports the formula engine: open shows the stored values only.
//
// - A sheet is an `x:sheet` (`CT_Sheet`, ECMA-376 Part 1, 18.2.19) in workbook order. Its name is
//   an `ST_Xstring` (22.9.2.19), decoded once here. The ordinal and the id of a sheet are fixed
//   for the snapshot: a sheet of a unique name has that name as its id, and two sheets of one
//   exact name get ids by position.
// - `fullCalcOnLoad` of `x:calcPr` (`CT_CalcPr`, 18.2.2) or of `x:sheetCalcPr`
//   (`CT_SheetCalcPr`, 18.3.1.79) marks the stored formula results of a sheet stale.
//   `calcCompleted` (`CT_CalcPr`) is reported as written. Each is an `xsd:boolean`, whose
//   whitespace collapses. A flag is never a proof of a value.
// - A snapshot is accepted only by the functions of this directory, which look up its state by
//   the snapshot object. A copy or an object that a host builds is refused.
// - The output of a pivot table (`x:location/@ref`, `CT_Location`, 18.10.1.49) is written by a
//   report refresh. The report preview of core tells, for each snapshot, which report owns a cell
//   and whether its stored output can be out of date. It compares the package with the package
//   that the store opened, so a snapshot is captured only from a store that
//   `openWorkbookSnapshot` made.
import {
  MAX_COLS,
  MAX_ROWS,
  WorkbookDocumentStore,
  type WorkbookDocumentStoreOptions,
  attr,
  decodeXstring,
  readXlsxCounted,
  type PackageReadCounts,
  NS,
  cellHasFormula,
  child,
  holdsWrappedValue,
  pivotTablePreview,
  sharedStringOrder,
  sheetIndex,
  sheetNameKey,
  workbookIndex,
  wrappedValue,
  xmlPartOf,
  type Element,
  type PivotTablePreview,
  type SheetIndex,
  type WorkbookIndex,
  type XlsxPackage,
  type ZipLimits,
} from '@xlsx-editor.dev/core/store';
import { cellStringItem, stringItemHidesText } from '@xlsx-editor.dev/core/cascade';
import type { CellArea, SheetId } from '../formula-engine/source';
import { boxIndex, type Block, type BoxIndex, type BoxVisits } from './box-index';
import { SheetKeys } from './sheet-keys';

/** One sheet of a snapshot. */
export interface SnapshotSheet {
  /** The 0-based position in `x:sheets`. */
  readonly ordinal: number;
  /** The id that a `CellSource` and a proof use for this sheet. */
  readonly id: SheetId;
  /** `x:sheet/@name`, decoded. */
  readonly name: string;
  /** The part of the sheet is a worksheet. */
  readonly worksheet: boolean;
  /**
   * A `fullCalcOnLoad` flag of the workbook or of the sheet asks for a full calculation: the raw
   * flags of the file, whether or not the sheet holds a formula. A read marks only formula
   * results stale with it.
   */
  readonly stale: boolean;
}

/** One immutable read of one store revision. Worker-local: never sent. */
export interface WorkbookSnapshot {
  /** The store revision at capture. */
  readonly revision: number;
  readonly sheets: readonly SnapshotSheet[];
  readonly calc: {
    readonly fullCalcOnLoad: boolean;
    /** `x:calcPr/@calcCompleted` as written, or null when absent or not an `xsd:boolean`. */
    readonly calcCompleted: boolean | null;
  };
  /** The work of this snapshot, counted where it happens. */
  work(): SnapshotWork;
}

/** The work of an open and of the reads of one snapshot. */
export interface SnapshotWork {
  /** Package reads of the open: 1 for `openWorkbookSnapshot`, 0 for `captureSnapshot`. */
  readonly packageReads: number;
  /** Stores made by the open: 1 for `openWorkbookSnapshot`, 0 for `captureSnapshot`. */
  readonly storeCreations: number;
  /** Sheets whose cell keys were sorted, once each. */
  readonly sheetsIndexed: number;
  /** Cell keys sorted. */
  readonly keysSorted: number;
  /** Report previews built: at most one for each snapshot. */
  readonly reportScans: number;
  /** Reports and report ranges examined to find the owner of a cell. */
  readonly reportVisits: number;
  /** Array formula and data table ranges examined to find the owner of a cell. */
  readonly blockVisits: number;
  /** Shared formula children whose master formula was moved: once each for a snapshot. */
  readonly translations: number;
  /** Code units of the master formulas that were moved. */
  readonly translatedUnits: number;
  /** Cells whose markup-compatibility branches were compared: once each for a snapshot. */
  readonly branchComparisons: number;
}

/**
 * Why a package has no snapshot. `ambiguous-workbook`: the sheet entries of the workbook part have
 * no single order (`x:sheets`, `CT_Sheets`, ECMA-376 Part 1, 18.2.20; `x:sheet`, 18.2.19), for
 * example an entry in a markup-compatibility wrapper (Part 3, 7.5 and 9.3), so a sheet position
 * cannot be assigned.
 */
export type OpenRefusal = 'unreadable-package' | 'no-workbook' | 'ambiguous-workbook';

/** Why a store has no snapshot: `openWorkbookSnapshot` did not make it, or it has no workbook. */
export type CaptureRefusal = 'unknown-store' | 'no-workbook' | 'ambiguous-workbook';

export type CaptureResult =
  | { readonly ok: true; readonly snapshot: WorkbookSnapshot }
  | { readonly ok: false; readonly refusal: CaptureRefusal };

export type OpenResult =
  | {
      readonly ok: true;
      readonly store: WorkbookDocumentStore;
      readonly counts: PackageReadCounts;
      readonly snapshot: WorkbookSnapshot;
    }
  | { readonly ok: false; readonly refusal: OpenRefusal };

/** The state of a snapshot that only this directory reads. */
export interface SnapshotState {
  readonly pkg: XlsxPackage;
  readonly book: WorkbookIndex;
  /** The package that the store opened, for the report preview. */
  readonly opened: XlsxPackage;
  /** Sheet ids by ordinal. */
  readonly ids: readonly SheetId[];
  readonly work: {
    packageReads: number;
    storeCreations: number;
    sheetsIndexed: number;
    keysSorted: number;
    reportScans: number;
    translations: number;
    translatedUnits: number;
    branchComparisons: number;
  };
  /** The counters of the box indexes. */
  readonly reportVisits: BoxVisits;
  readonly blockVisits: BoxVisits;
  /** Sorted cell keys by sheet ordinal, made on first use. */
  readonly keys: Map<number, SheetKeys>;
  /** The report preview, made on first use. */
  preview: PivotTablePreview | undefined;
  /** The array formula and data table ranges of each sheet ordinal, made on first use. */
  readonly blocks: Map<number, BoxIndex<Block> | null>;
  /** The report output ranges of each sheet, by `sheetNameKey`, made on first use. */
  readonly reports: Map<string, BoxIndex<ReportBox>>;
  /** Whether the order of the shared string items is proven, read on first use. */
  sharedOrder: boolean | undefined;
  /** The cell index of each sheet, or null for none, made once (`sheetIndexOf`). */
  readonly indexes: Map<number, SheetIndex | null>;
  /** Positions that require cell visibility evidence before revealing formula text. */
  readonly protectedSheets: Set<number>;
  /** Whether the branches of a cell disagree (`wrappedDisagree`), by cell, read once. */
  readonly disagreements: Map<Element, boolean>;
}

const states = new WeakMap<WorkbookSnapshot, SnapshotState>();
/** The package that each store of `openWorkbookSnapshot` opened. */
const openedPackages = new WeakMap<WorkbookDocumentStore, XlsxPackage>();

/** The state of a snapshot that `captureSnapshot` made, or undefined for any other object. */
export function snapshotState(snapshot: WorkbookSnapshot): SnapshotState | undefined {
  return states.get(snapshot);
}

const isXmlSpace = (c: number) => c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d;

/**
 * An `xsd:boolean`, or null when absent or not one. The type collapses whitespace, so XML
 * whitespace around the value is allowed; no other whitespace is.
 */
export function xsdBoolean(raw: string | undefined): boolean | null {
  if (raw === undefined) return null;
  let a = 0;
  let b = raw.length;
  while (a < b && isXmlSpace(raw.charCodeAt(a))) a += 1;
  while (b > a && isXmlSpace(raw.charCodeAt(b - 1))) b -= 1;
  const value = raw.slice(a, b);
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return null;
}

/** The sheet ids of a workbook: a unique name is its id; a repeated name gets a position id. */
function sheetIds(names: readonly string[]): SheetId[] {
  const exact = new Map<string, number>();
  for (const name of names) exact.set(name, (exact.get(name) ?? 0) + 1);
  const taken = new Set<string>(names);
  return names.map((name, i) => {
    if (exact.get(name) === 1) return name;
    let id = `[${i}]${name}`;
    for (let k = 1; taken.has(id); k += 1) id = `[${i}.${k}]${name}`;
    taken.add(id);
    return id;
  });
}

function capture(
  pkg: XlsxPackage,
  revision: number,
  opened: XlsxPackage,
  first: boolean
): WorkbookSnapshot | 'no-workbook' | 'ambiguous-workbook' {
  const book = workbookIndex(pkg);
  if (!book) return 'no-workbook';
  const workbookRoot = xmlPartOf(pkg, book.mainPart)?.root;
  if (!singleSheetList(workbookRoot)) return 'ambiguous-workbook';
  const names = book.sheets.map((entry) => decodeXstring(entry.name));
  const ids = sheetIds(names);
  // Every `x:calcPr` (`CT_CalcPr`, 18.2.2) that a reader can see, in any markup-compatibility
  // branch too (Part 3, 9.3): one that asks for a full calculation makes the request.
  const calcs = markupCandidates(workbookRoot, 'calcPr');
  const fullCalcOnLoad = calcs.some((c) => xsdBoolean(attr(c, 'fullCalcOnLoad')) === true);
  const completed = calcs.map((c) => xsdBoolean(attr(c, 'calcCompleted')));
  const calcCompleted = completed.every((v) => v === completed[0]) ? (completed[0] ?? null) : null;
  const sheets = book.sheets.map((entry, ordinal): SnapshotSheet => {
    const root = entry.kind === 'worksheet' ? xmlPartOf(pkg, entry.partName)?.root : undefined;
    // Each `x:sheetCalcPr` (`CT_SheetCalcPr`, 18.3.1.79) of the part, wrapped ones included.
    const sheetFlag = markupCandidates(root, 'sheetCalcPr').some(
      (c) => xsdBoolean(attr(c, 'fullCalcOnLoad')) === true
    );
    return Object.freeze({
      ordinal,
      id: ids[ordinal]!,
      name: names[ordinal]!,
      worksheet: entry.kind === 'worksheet' && root !== undefined,
      stale: fullCalcOnLoad || sheetFlag,
    });
  });
  const work = {
    packageReads: first ? 1 : 0,
    storeCreations: first ? 1 : 0,
    sheetsIndexed: 0,
    keysSorted: 0,
    reportScans: 0,
    translations: 0,
    translatedUnits: 0,
    branchComparisons: 0,
  };
  const reportVisits: BoxVisits = { visits: 0 };
  const blockVisits: BoxVisits = { visits: 0 };
  const snapshot: WorkbookSnapshot = Object.freeze({
    revision,
    sheets: Object.freeze(sheets),
    calc: Object.freeze({ fullCalcOnLoad, calcCompleted }),
    work: (): SnapshotWork =>
      Object.freeze({
        ...work,
        reportVisits: reportVisits.visits,
        blockVisits: blockVisits.visits,
      }),
  });
  states.set(snapshot, {
    pkg,
    book,
    opened,
    ids: Object.freeze(ids),
    work,
    keys: new Map(),
    preview: undefined,
    blocks: new Map(),
    reports: new Map(),
    reportVisits,
    blockVisits,
    sharedOrder: undefined,
    indexes: new Map(),
    protectedSheets: new Set(),
    disagreements: new Map(),
  });
  return snapshot;
}

/**
 * Open a workbook: one bounded package read, one store, and a snapshot of its first revision. No
 * formula is evaluated. `store` sets the options of the store, such as the history limit of a
 * connected session (`HISTORY_BYTES_CONNECTED`).
 */
export function openWorkbookSnapshot(
  bytes: Uint8Array,
  zip?: ZipLimits,
  store?: WorkbookDocumentStoreOptions
): OpenResult {
  const { result: read, counts } = readXlsxCounted(bytes, zip);
  // A package with no workbook part of a known content type is `not-a-workbook` in core.
  if (!read.ok)
    return {
      ok: false,
      refusal: read.error.reason === 'not-a-workbook' ? 'no-workbook' : 'unreadable-package',
    };
  if (!workbookIndex(read.pkg)) return { ok: false, refusal: 'no-workbook' };
  const opened = new WorkbookDocumentStore(read.pkg, store);
  const snapshot = capture(opened.package, opened.revision, read.pkg, true);
  if (typeof snapshot === 'string') return { ok: false, refusal: snapshot };
  openedPackages.set(opened, read.pkg);
  return { ok: true, store: opened, snapshot, counts };
}

/**
 * A snapshot of the current revision of a store that `openWorkbookSnapshot` made, after edits,
 * with no serialization.
 */
export function captureSnapshot(store: WorkbookDocumentStore): CaptureResult {
  const opened = openedPackages.get(store);
  if (!opened) return { ok: false, refusal: 'unknown-store' };
  const snapshot = capture(store.package, store.revision, opened, false);
  return typeof snapshot === 'string' ? { ok: false, refusal: snapshot } : { ok: true, snapshot };
}

/**
 * The cell index of a sheet part of a snapshot, or undefined when it has no `x:sheetData`. A
 * part of another sheet kind with `x:sheetData` has an index too: its formulas are unavailable.
 */
export function sheetIndexOf(state: SnapshotState, ordinal: number): SheetIndex | undefined {
  const kept = state.indexes.get(ordinal);
  if (kept !== undefined) return kept ?? undefined;
  const entry = state.book.sheets[ordinal];
  const part = entry ? xmlPartOf(state.pkg, entry.partName) : undefined;
  // `CT_Worksheet` (ECMA-376 Part 1, 18.3.1.99; 18.3.1.80) holds exactly one `x:sheetData`
  // (`minOccurs="1" maxOccurs="1"` in the schema). With none, two, or one in a markup-compatibility
  // branch (Part 3, 7.5), the cells have no single meaning, and the sheet is unavailable.
  // Read x:sheetProtection (@sheet, CT_SheetProtection, 18.3.1.85)
  // during the same pass, including every candidate in alternate markup.
  // Withhold text if any branch needs the cell protection at 18.8.33.
  const data: Element[] = [];
  let seenProtection = false;
  visitMarkupChildren(part?.root, (el) => {
    if (el.local === 'sheetData') data.push(el);
    if (el.local !== 'sheetProtection') return;
    const flag = attr(el, 'sheet');
    if (seenProtection || (flag !== undefined && xsdBoolean(flag) !== false))
      state.protectedSheets.add(ordinal);
    seenProtection = true;
  });
  const index =
    part && data.length === 1 && part.root.children.includes(data[0]!) ? sheetIndex(part) : null;
  state.indexes.set(ordinal, index);
  return index ?? undefined;
}

/**
 * The `x:<local>` children of a root, and the `x:<local>` elements that a reader can see in their
 * place: in a branch of `mc:AlternateContent` (ECMA-376 Part 3, 7.5 to 7.7; a reader can take any
 * branch, 9.3), or in an element of another namespace, which a ProcessContent name pair on it or
 * on an ancestor makes a reader unwrap (7.2, 7.3 and 9.2), nested ones included. Only the
 * elements outside SpreadsheetML are walked, each once.
 */
export function markupCandidates(root: Element | undefined, local: string): Element[] {
  const found: Element[] = [];
  visitMarkupChildren(root, (el) => {
    if (el.local === local) found.push(el);
  });
  return found;
}

function visitMarkupChildren(root: Element | undefined, visit: (el: Element) => void) {
  const stack: Element[] = [];
  const take = (n: Element['children'][number]) => {
    if (n.type !== 'element') return;
    if (n.ns === NS.x) {
      visit(n);
    } else if (n.children.length > 0) stack.push(n);
  };
  for (const n of root?.children ?? []) take(n);
  while (stack.length > 0) for (const k of stack.pop()!.children) take(k);
}

/**
 * Whether the workbook part has one direct `x:sheets` (`CT_Workbook` requires one) that holds only
 * `x:sheet` children (`CT_Sheets`, 18.2.20), so each sheet has one position.
 */
function singleSheetList(root: Element | undefined): boolean {
  const lists = markupCandidates(root, 'sheets');
  if (!root || lists.length !== 1 || !root.children.includes(lists[0]!)) return false;
  return lists[0]!.children.every(
    (n) => n.type !== 'element' || (n.ns === NS.x && n.local === 'sheet')
  );
}

/** The cell keys of a sheet in ascending order (row by row), sorted once per snapshot. */
export function sortedKeys(state: SnapshotState, ordinal: number, index: SheetIndex): SheetKeys {
  const kept = state.keys.get(ordinal);
  if (kept) return kept;
  return consumeSteps(keySteps(state, ordinal, index));
}

/** The synchronous source follows the same steps without yielding to a scheduler. */
export function consumeSteps<T>(steps: Generator<undefined, T>): T {
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

/**
 * Rows arrive in ascending order. Only the cells inside a row may be
 * out of order. Limit each sort to one row, and reserve work before
 * building the keys. Never cache a partial list on cancellation.
 */
export function* keySteps(
  state: SnapshotState,
  ordinal: number,
  index: SheetIndex
): Generator<undefined, SheetKeys> {
  const kept = state.keys.get(ordinal);
  if (kept) return kept;
  return yield* onceReady(state.keys, ordinal, collectKeys(state, index));
}

/** A page or another job can finish the same immutable read while a build is paused. */
export function* onceReady<T>(
  cache: Map<number, T>,
  ordinal: number,
  pending: Generator<undefined, T>
): Generator<undefined, T> {
  for (;;) {
    const ready = cache.get(ordinal);
    if (ready !== undefined) return ready;
    const next = pending.next();
    if (next.done) {
      cache.set(ordinal, next.value);
      return next.value;
    }
    yield undefined;
  }
}

// Core reports every cell out of order. An unavailable sheet can still
// have formula positions. Keep those positions in the same row order as
// a valid sheet (x:sheetData, CT_SheetData, ECMA-376 Part 1, 18.3.1.80,
// x:row, CT_Row, 18.3.1.73). Buffer at most one row on this path.
function* orderRows(cells: Iterable<number>): Generator<number | undefined> {
  const row: number[] = [];
  let previous = -1;
  let unordered = false;
  for (const key of cells) {
    yield undefined;
    if (Math.floor(key / MAX_COLS) !== Math.floor(previous / MAX_COLS)) {
      if (unordered) row.sort((a, b) => a - b);
      yield* row;
      row.length = 0;
      unordered = false;
    } else if (key < previous) unordered = true;
    row.push(key);
    previous = key;
  }
  if (unordered) row.sort((a, b) => a - b);
  yield* row;
}

function* collectKeys(state: SnapshotState, index: SheetIndex): Generator<undefined, SheetKeys> {
  const cells = index.cells.keys();
  const keys = yield* SheetKeys.build(index.problems.length ? orderRows(cells) : cells);
  state.work.sheetsIndexed += 1;
  state.work.keysSorted += keys.length;
  return keys;
}

/** The output range of a report on one sheet, and whether its stored cells can be out of date. */
export interface ReportBox extends CellArea {
  /** The report is `stale`, `missing` or `unavailable`, or core cannot name one owner. */
  readonly stale: boolean;
}

/** Every cell of a sheet: the owner of a sheet with more report ranges than an index takes. */
const WHOLE_SHEET: ReportBox = Object.freeze({
  top: 0,
  left: 0,
  bottom: MAX_ROWS - 1,
  right: MAX_COLS - 1,
  stale: true,
});

/**
 * The index of the report output ranges that hold cells of a sheet, by the owner rule of
 * `pivotOutputOwner` (core): a report of the sheet, or a report with a `shared-part` or
 * `ambiguous-sheet` problem on any sheet. The preview names the sheet by its raw `@name`
 * (`CT_Sheet`, ECMA-376 Part 1, 18.2.19; `ST_Xstring`, 22.9.2.19), so the name is decoded before
 * its `sheetNameKey` is compared with the decoded name of the sheet. Two sheets of one key get the
 * reports of both: an owner is never missed. Two ranges that meet have no single
 * owner, so both are stale. A sheet with more than `MAX_SHEET_BOXES` ranges is owned in whole and
 * stale. Made once for each sheet of a snapshot, from one report preview.
 */
export function reportIndex(state: SnapshotState, sheetName: string): BoxIndex<ReportBox> {
  const key = sheetNameKey(sheetName);
  const kept = state.reports.get(key);
  if (kept) return kept;
  if (!state.preview) {
    state.preview = pivotTablePreview(state.pkg, { opened: state.opened });
    state.work.reportScans += 1;
  }
  const found: ReportBox[] = [];
  for (const t of state.preview.tables) {
    state.reportVisits.visits += 1;
    const ambiguous = t.problems.some(
      (p) => p.code === 'shared-part' || p.code === 'ambiguous-sheet'
    );
    if (!ambiguous && sheetNameKey(decodeXstring(t.sheet)) !== key) continue;
    // A report of the sheet with no readable `x:location` can own any cell: the whole sheet.
    const b = t.location?.box;
    if (!b) {
      found.push(WHOLE_SHEET);
      continue;
    }
    const stale = ambiguous || t.state !== 'unverified';
    found.push({ top: b[0], left: b[1], bottom: b[2], right: b[3], stale });
  }
  const first = boxIndex(found, state.reportVisits);
  let index = first ? first : boxIndex([WHOLE_SHEET], state.reportVisits)!;
  if (first && found.length > 1) {
    const marked = found.map((box) =>
      Object.freeze({ ...box, stale: box.stale || first.meeting(box).length > 1 })
    );
    index = boxIndex(marked, state.reportVisits)!;
  }
  state.reports.set(key, index);
  return index;
}

/** The report output range that holds a cell, or undefined. */
export function reportAt(
  state: SnapshotState,
  sheetName: string,
  row: number,
  col: number
): ReportBox | undefined {
  return reportIndex(state, sheetName).at(row, col);
}

/** Whether the order of the shared string items is proven (core `sharedStringOrder`). */
function sharedOrderProven(state: SnapshotState): boolean {
  if (state.sharedOrder === undefined) {
    const root = xmlPartOf(state.pkg, state.book.sharedStringsPart)?.root;
    state.sharedOrder = root === undefined || sharedStringOrder(root) !== undefined;
  }
  return state.sharedOrder;
}

/**
 * The text of an element whose children are all text, or undefined when it has an element child.
 * An element of another namespace inside a text element, such as an ignorable annotation or an
 * `mc:AlternateContent` (ECMA-376 Part 3, 7.2, 7.3 and 7.5), is removed, unwrapped, or replaced
 * by one branch by a reader (9.2 to 9.4), so the text of the element has no single value: the
 * joined text of every descendant is never read as it.
 */
export function plainText(el: Element): string | undefined {
  let out = '';
  for (const n of el.children) {
    if (n.type !== 'text') return undefined;
    out += n.value;
  }
  return out;
}

/** Whether a text element, such as `x:v` or `x:f`, has an element child (see {@link plainText}). */
export const textHoldsMarkup = (el: Element | undefined): boolean =>
  el !== undefined && el.children.some((n) => n.type === 'element');

/**
 * Whether the stored value of a cell has no single meaning, so a read gives `unknown`:
 *
 * - an `x:v` (`ST_Xstring`, Part 1, 18.3.1.96), direct or of the branch of a wrapped formula,
 *   with an element child ({@link plainText}); a shared string index in it is no index either;
 * - value content (`x:v`, `x:is`) only in a child in another namespace, `mc:AlternateContent`
 *   (ECMA-376 Part 3, 7.5) included, with no formula: core reads no value from it;
 * - a string item (`x:si`, `CT_Rst`, Part 1, 18.4.8; or `x:is`) with text that core does not
 *   read (`stringItemHidesText`);
 * - a shared string index (`@t="s"`, `ST_CellType`, 18.18.11) when the order of the items of
 *   `x:sst` (`CT_Sst`, 18.4.9) is not proven, so the index can name another item.
 *
 * A formula cell keeps the formula choice of core (`wrappedFormula`); see {@link wrappedDisagree}.
 */
export function valueOpaque(state: SnapshotState, cell: Element): boolean {
  if (textHoldsMarkup(child(cell, 'x:v'))) return true;
  const formula = cellHasFormula(cell);
  if (!formula && holdsWrappedValue(cell)) return true;
  if (formula && textHoldsMarkup(wrappedValue(cell))) return true;
  const t = attr(cell, 't');
  if (t === 's' && !sharedOrderProven(state)) return true;
  if (t !== 's' && t !== 'inlineStr') return false;
  return stringItemHidesText(cellStringItem(state.pkg, state.book, cell));
}

// Text with an element child has no single value (`plainText`), so it never equals another.
const sameFormula = (a: Element, b: Element) =>
  plainText(a) !== undefined &&
  plainText(a) === plainText(b) &&
  attr(a, 't') === attr(b, 't') &&
  attr(a, 'ref') === attr(b, 'ref') &&
  attr(a, 'si') === attr(b, 'si');

/**
 * Whether the branches of a cell can read as different contents. A wrapped formula has one
 * meaning only when the cell has exactly one `mc:AlternateContent` child (ECMA-376 Part 3, 7.5)
 * that holds only `mc:Choice` children (7.6) and one `mc:Fallback` child (7.7), and each of these
 * branches holds exactly one `x:f`, the same in text, `@t`, `@ref`, and `@si`, with at most an
 * `x:v` next to it: a reader takes the first Choice that it understands, else the Fallback
 * (9.3), so each branch can be the content that a reader sees. A missing or empty Fallback, an empty Choice, a branch with a constant, a
 * nested wrapper, value content outside the wrapper, or a child in another namespace can each
 * give a reader other content. Core shows the formula of its branch choice; a run never reads
 * such a cell.
 */
export function wrappedDisagree(state: SnapshotState, cell: Element): boolean {
  if (!holdsWrappedValue(cell)) return false;
  // The cells of a snapshot never change, so each one is compared once for the snapshot.
  const known = state.disagreements.get(cell);
  if (known !== undefined) return known;
  state.work.branchComparisons += 1;
  const found = branchesDisagree(cell);
  state.disagreements.set(cell, found);
  return found;
}

function branchesDisagree(cell: Element): boolean {
  let wrappers = 0;
  let first: Element | undefined;
  for (const n of cell.children) {
    if (n.type !== 'element' || n.ns === NS.x) {
      if (n.type === 'element' && (n.local === 'f' || n.local === 'v' || n.local === 'is'))
        return true;
      continue;
    }
    if (n.ns !== NS.mc || n.local !== 'AlternateContent' || (wrappers += 1) > 1) return true;
    let fallbacks = 0;
    for (const branch of n.children) {
      if (branch.type !== 'element') continue;
      if (branch.ns !== NS.mc) return true;
      if (branch.local === 'Fallback') fallbacks += 1;
      else if (branch.local !== 'Choice') return true;
      let f: Element | undefined;
      for (const k of branch.children) {
        if (k.type !== 'element') continue;
        if (k.ns !== NS.x || (k.local !== 'f' && k.local !== 'v')) return true;
        if (k.local === 'f') {
          if (f) return true;
          f = k;
        }
      }
      if (!f) return true;
      if (!first) first = f;
      else if (!sameFormula(f, first)) return true;
    }
    if (fallbacks !== 1) return true;
  }
  return false;
}
