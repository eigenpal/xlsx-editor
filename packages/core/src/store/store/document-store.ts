// The document store: the single source of truth and the only write path.
//
// One transaction = one atomic publication = at most one history entry (DOCX Editor's
// TreeDocumentStore contract, through pptx-editor/packages/core/src/store/store/
// document-store.ts at 1943d2c9). `transact` stages every op against a working package; nothing
// is visible until all ops apply and the touched parts pass their checks, so a refused op leaves
// the revision, the package, and every subscriber exactly as they were.
//
// Differences from PPTX Editor, each for a reason:
// - A history entry records inverse ops, never package snapshots (design D2). Undo applies the
//   inverse ops as a new transaction, and its own inverse becomes the redo entry. An inverse
//   restores whole rows, so it can overwrite a later change in the same row by another writer;
//   the collaboration change decides the position model and the inverse granularity (design D10).
// - No `remote`, `projection`, or `awareness` origin, no `merged` flag, and no `block`: those
//   serve collaboration and progressive open, which this change does not have (design D10).
// - No history groups. A history entry keeps the selection before and after its transaction
//   when the caller supplies them, as DOCX Editor's package history does
//   (docx-editor/packages/core/src/store/store/package-history-selection.ts): undo gives back
//   the selection before, and redo the selection after. The store copies and freezes them, and
//   never reads them. Three differences from DOCX Editor: the caller passes the selections as
//   transaction options, not through the context callbacks `selectionBefore` and
//   `selectionAfter`; an omitted `selectionAfter` stays omitted, with no default from the caret;
//   and a selection keeps its anchor and its focus corner, which DOCX Editor's `SelectionMark`
//   (docx-editor/packages/core/src/store/store/tree-store.ts) does not keep, because a grid
//   range needs the corner that Shift+Arrow extends.
// - No `replaceParts`: nothing replaces whole parts, and listener errors go to the host's
//   `reportError`. The one constructor option is the history byte limit.
// - A transaction outside the history (`system`, or `recordsHistory: false`) clears both
//   stacks: the inverse ops of older entries were made against a package that no longer
//   holds, and one of them could restore a shorter styles part under a cell that this
//   transaction pointed past it (a repair prompt). The side effects of designs D3 and D5 (the
//   stale flag and the dropped calculation chain) are not separate transactions: `applyOps`
//   adds them to the transaction that needs them, with no inverse, so one user command is one
//   revision and one undo step, and undo never brings the stale chain back or clears the flag.
// - The package that a save writes is the save copy (`saveCopy`): the current package with the
//   save copy ops applied (`pivot-invalidation.ts`), never a transaction. It keeps a source edit
//   of the session in the file as `@invalid` on the pivot caches that the edit can make out of
//   date (ECMA-376 Part 1, 18.10.1.67), and leaves the live package, the revision, and the history
//   as they were. To compare content with the opened workbook, the store keeps the opened package
//   only when it holds a pivot cache definition part.
// - A save-copy store (`createSaveCopyStore`; server task 2.4, design section 5 of the change
//   `server-workbook-calculation`) is a disposable store over a pinned package. Its `transact`
//   takes only the internal cached results write (`cached-results.ts`), alone, outside the
//   history, and refuses every `WorkbookOp`. Every other store refuses that write. The write is
//   not a `WorkbookOp`, and an object of its shape that `cachedResultsWrite` did not make is
//   refused, so no client batch can reach it. Its commit lists no op, and it adds no stale flag
//   and no chain drop. It commits at most one write: revision 0, then 1.
// - The history is bounded by entries (`HISTORY_LIMIT`) and by the charged bytes of both stacks
//   together (`historyByteLimit`; change `workbook-action-performance`, task 4.3). Each entry keeps
//   the charge of what its inverse ops hold and the package after it does not share
//   (`history-charge.ts`). A new entry, and an entry that undo or redo moves to the other stack,
//   gets its charge again, because its inverse ops are new; an immediate undo or redo reuses an
//   exact charge (`KnownCharge`). An entry is never kept in part. An entry whose own charge passes
//   the limit, on either stack and after later moves, is refused with `history-limit` before
//   anything changes. The charge keeps room for the stale flag that a later edit can set in the
//   workbook part that the entry holds (`staleRoom`). When the limits are passed, the oldest undo
//   entries go first, then the farthest redo entries. Normally the entry that just moved stays, so
//   each entry that commits can be undone and redone. Two exceptions drop a kept entry. The entry
//   that created the shared string table is charged for the items that later edits append, and goes
//   as the oldest when that passes the limit. The limit never refuses an undo or a redo: a moved
//   entry that holds more than its charge at commit and no longer fits is dropped, with the entries
//   beyond it on the stack that it would join.
// The store holds no session state in the tree: history lives here, and so do the part names of
// the package that the store opened. A sheet whose part is not among them is a sheet that an add
// op of the session made, which the sheet ops can rename and delete in a workbook whose content
// refuses that for the sheets of the file (`sheetEditBlocker`). The store tracks the hidden attributes
// created by a filter in this session (`table-edit/filter-baseline.ts`).
//
// Listeners are isolated: one that throws does not stop delivery to the others, and never makes
// a committed transaction look failed.

import type { XlsxPackage } from '../package/package.ts';
import { applyOps, type HistoryOp, type OpRejection, type WorkbookOp } from './ops.ts';
import { inverseCharge, holdsSharedStrings, sharedStringsGrowth } from './history-charge.ts';
import {
  defaultHistoryByteLimit,
  KnownCharge,
  movedCharge,
  noteHistory,
  type HistoryCharge,
} from './history-record.ts';
import { partNamesOf } from '../structure/blockers.ts';
import { touchedPartViolation } from './part-checks.ts';
import { tableGuardRejection } from '../table-edit/header-guard.ts';
import { reportListenerError } from './listener-error.ts';
import { sameNode } from './calc.ts';
import { carryRowFacts } from './row-fact-carry.ts';
import { sheetByName, sheetNameKey, workbookIndex } from '../workbook/workbook-index.ts';
import type { RangeBox } from './clear-range.ts';
import { setHistoryDepthReader } from './history-depth.ts';
import { holdsPivotCache, pivotSaveCopy } from '../pivot/pivot-invalidation.ts';
import {
  applyCachedResults,
  madeCachedResults,
  namesCachedResults,
  type CachedResultsWrite,
} from './cached-results.ts';
import { FilterBaseline } from '../table-edit/filter-baseline.ts';
import {
  TableFilterPages,
  tableRowVisibility,
  type TableFilterItemsRequest,
  type TableFilterItems,
  type FilterPage,
  type TableRowVisibility,
  type FilterRead,
} from '../table-edit/filter.ts';
import {
  worksheetFilterItems,
  worksheetRowVisibility,
  type WorksheetFilterItemsRequest,
  type WorksheetRowVisibility,
} from '../table-edit/worksheet-filter.ts';
// Defined as `true` in the package build, so each work count below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** What made a transaction. */
export type TransactOrigin = 'user' | 'undo' | 'redo' | 'system';

/** What a committed transaction changed. */
export interface StoreChange {
  readonly fromRevision: number;
  readonly toRevision: number;
  readonly origin: TransactOrigin;
  /** Part names whose content changed. Layout re-does only what these touch. */
  readonly parts: readonly string[];
  readonly label?: string;
  /**
   * The ops as committed, with the side-effect ops that the transaction added at the end. An
   * undo or a redo commits inverse ops (`InverseOp`), which `transact` does not take.
   */
  readonly ops: readonly HistoryOp[];
}

/** The outcome of a transaction. */
export type TransactResult =
  | { readonly ok: true; readonly revision: number }
  | { readonly ok: false; readonly rejection: OpRejection };

/** Options for one transaction. */
export interface TransactOptions {
  /** A short label for the history entry (`set value`). */
  readonly label?: string;
  /** What made the transaction; `user` when omitted. */
  readonly origin?: TransactOrigin;
  /**
   * Whether this transaction enters the undo stack. Omitted: `true` for `user`, `false` for
   * `system`. A transaction outside the history clears the undo and redo stacks. The stale
   * flag is not such a transaction: it is a side effect of the user transaction.
   */
  readonly recordsHistory?: boolean;
  /**
   * The revision that the caller read the references of its ops against. When the store has
   * moved on since, the transaction is refused with `stale-revision`, because a reference can
   * now name another cell (a structural edit moved it). Omitted: the current revision.
   */
  readonly baseRevision?: number;
  /**
   * The selection before the transaction, kept with its history entry:
   * {@link WorkbookDocumentStore.selectionForUndo} gives it back. Omitted: undo of the entry
   * names no selection.
   */
  readonly selectionBefore?: HistorySelection;
  /**
   * The selection after the transaction, kept with its history entry:
   * {@link WorkbookDocumentStore.selectionForRedo} gives it back. Omitted: redo of the entry
   * names no selection. Its sheet is a worksheet after the ops, so a rename or an add can name
   * the new sheet.
   */
  readonly selectionAfter?: HistorySelection;
  /** The selection after, from the workbook after the ops, in place of `selectionAfter`. @internal */
  readonly selectAfter?: (after: XlsxPackage) => HistorySelection;
  /**
   * The name of the sheet that the transaction edits, kept with its history entry also when
   * it keeps no selection: {@link WorkbookDocumentStore.sheetForUndo} gives it back, so a host
   * can name the sheet that an undo or a redo changes. It is a worksheet before or after the
   * ops: a delete names the deleted sheet, and an add the added one.
   */
  readonly sheet?: string;
}

/** A cell of a {@link HistorySelection}, 0-based. */
export interface HistoryCell {
  readonly row: number;
  readonly col: number;
}

/**
 * A selection that a history entry keeps: a sheet by name, a range, the active cell, the
 * anchor that the range extends from, and the focus corner that Shift+Arrow moves.
 */
export interface HistorySelection {
  readonly sheet: string;
  /** The range that holds the active cell. */
  readonly range: RangeBox;
  readonly active: HistoryCell;
  readonly anchor: HistoryCell;
  readonly focus: HistoryCell;
  /**
   * Every range of a selection of two or more ranges, in the order of selection, or absent for
   * one range. `range` is `ranges[activeRange]`.
   */
  readonly ranges?: readonly RangeBox[];
  /** The position in `ranges` of the range that holds the active cell. Present with `ranges`. */
  readonly activeRange?: number;
}

const frozenCell = (c: HistoryCell): HistoryCell => Object.freeze({ row: c.row, col: c.col });

/**
 * The most ranges that a history selection keeps: the editor's `MAX_SELECTION_RANGES`, which the
 * store lane cannot import. A test keeps the two equal. A host transaction can name more.
 */
const HISTORY_RANGES = 64;

/** A frozen copy of a selection, so no caller can change what the history keeps. */
function frozenSelection(s: HistorySelection): HistorySelection {
  const box = ([top, left, bottom, right]: RangeBox): RangeBox =>
    Object.freeze([top, left, bottom, right] as const);
  const kept = s.ranges?.slice(0, HISTORY_RANGES);
  const ranges = kept && kept.length > 1 ? kept : undefined;
  // `range` is the active range; past the kept ranges, the last kept range is active.
  const at = !ranges
    ? 0
    : Number.isInteger(s.activeRange) && s.activeRange! >= 0 && s.activeRange! < ranges.length
      ? s.activeRange!
      : ranges.length - 1;
  // When the active range moved, the active cell moves to its first corner, so it stays inside.
  const holds = (
    [top, left, bottom, right]: RangeBox,
    { row, col }: { row: number; col: number }
  ) => row >= top && row <= bottom && col >= left && col <= right;
  const moved = ranges !== undefined && !holds(ranges[at]!, s.active);
  const corner = moved ? { row: ranges[at]![0], col: ranges[at]![1] } : undefined;
  return Object.freeze({
    sheet: s.sheet,
    range: box(ranges ? ranges[at]! : s.range),
    active: frozenCell(corner ?? s.active),
    anchor: frozenCell(corner ?? s.anchor),
    focus: frozenCell(corner ?? s.focus),
    ...(ranges ? { ranges: Object.freeze(ranges.map(box)), activeRange: at } : {}),
  });
}

/** What a transaction changed that can change what the text of a formula refers to. */
interface ReferenceEdit {
  /** Rows or columns moved on a sheet. */
  readonly axis: boolean;
  /** The names of the sheets that were renamed, moved, or deleted. */
  readonly sheets: readonly string[];
  /** A sheet was added, renamed, moved, or deleted: a span of sheets can hold other sheets. */
  readonly order: boolean;
}

/** The reference edit of `ops`, or undefined when they hold none. */
function referenceEditOf(ops: readonly WorkbookOp[]): ReferenceEdit | undefined {
  let axis = false;
  let order = false;
  const sheets: string[] = [];
  for (const op of ops) {
    if (
      op.op === 'insertRows' ||
      op.op === 'deleteRows' ||
      op.op === 'insertColumns' ||
      op.op === 'deleteColumns'
    )
      axis = true;
    else if (op.op === 'renameSheet') sheets.push(op.sheet, op.name);
    else if (op.op === 'moveSheet' || op.op === 'deleteSheet') sheets.push(op.sheet);
    order ||= op.op === 'addSheet' || sheets.length > 0;
  }
  return axis || order ? { axis, sheets, order } : undefined;
}

interface HistoryEntry {
  /** The identity of the entry: a move between the stacks keeps it (`historyDepth`). */
  readonly id: object;
  /** The ops that undo the entry, in the order to apply them. */
  readonly inverse: readonly HistoryOp[];
  /** The charged bytes of what the entry holds now (`inverseCharge`, `undo`). */
  readonly charge: number;
  /** What an undo or a redo of the entry changes again for the text of a formula. */
  readonly references?: ReferenceEdit;
  readonly label?: string;
  readonly sheet?: string;
  readonly selectionBefore?: HistorySelection;
  readonly selectionAfter?: HistorySelection;
}

/** The most that an entry holds on either stack, after any number of moves (`inverseCharge`). */
const largest = (c: HistoryCharge): number =>
  Math.max(c.undo, c.redo, c.again, c.redoAgain) + c.staleRoom;

/** The most that an entry holds on the redo stack, after any number of moves (`inverseCharge`). */
const largestRedo = (c: HistoryCharge): number => Math.max(c.redo, c.redoAgain) + c.staleRoom;

/** The sheet and the selections of an entry, the selections copied, when they are present. */
function selectionsOf(s: {
  readonly selectionBefore?: HistorySelection;
  readonly selectionAfter?: HistorySelection;
  readonly sheet?: string;
}): Pick<HistoryEntry, 'sheet' | 'selectionBefore' | 'selectionAfter'> {
  return {
    ...(s.sheet !== undefined ? { sheet: s.sheet } : {}),
    ...(s.selectionBefore ? { selectionBefore: frozenSelection(s.selectionBefore) } : {}),
    ...(s.selectionAfter ? { selectionAfter: frozenSelection(s.selectionAfter) } : {}),
  };
}

/**
 * The first sheet name of the history options that is not a worksheet name, or undefined. The
 * selection before names a sheet of the package before the ops, and the selection after a
 * sheet of the package after them (a rename or an add gives a new name). `sheet`, the sheet
 * that the ops change, can be in either: a delete removes it, and an add creates it.
 */
function unknownHistorySheet(
  before: XlsxPackage,
  after: XlsxPackage,
  o: TransactOptions
): string | undefined {
  const indexes = [workbookIndex(before), workbookIndex(after)];
  const worksheet = (name: string, at: readonly (0 | 1)[]) =>
    at.some((i) => {
      const index = indexes[i];
      return !!index && sheetByName(index, name)?.kind === 'worksheet';
    });
  const checks: [string | undefined, readonly (0 | 1)[]][] = [
    [o.sheet, [0, 1]],
    [o.selectionBefore?.sheet, [0]],
    [o.selectionAfter?.sheet, [1]],
  ];
  return checks.find(([name, at]) => name !== undefined && !worksheet(name, at))?.[0];
}

const HISTORY_LIMIT = 200;

/**
 * The default limit of the history of a store, in charged bytes: 256 MiB, for one editor in one
 * page. The charge estimates the heap bytes that the inverse ops of the undo and redo entries
 * hold and the current workbook does not share (method 1, calibrated against measured heap; see
 * `WorkbookDocumentStoreOptions.historyByteLimit`). It is an estimate, not a measured size.
 *
 * @public
 */
export const HISTORY_BYTES_STANDALONE = 256 * 2 ** 20;

/**
 * The history limit for a store that a connected server keeps for each session, in charged
 * bytes: 64 MiB. Pass it as `historyByteLimit`.
 *
 * @public
 */
export const HISTORY_BYTES_CONNECTED = 64 * 2 ** 20;

/**
 * The options of a {@link WorkbookDocumentStore}.
 *
 * @public
 */
export interface WorkbookDocumentStoreOptions {
  /**
   * The most charged bytes that the undo and redo entries together keep:
   * {@link HISTORY_BYTES_STANDALONE} when omitted, {@link HISTORY_BYTES_CONNECTED} for a
   * connected session. A finite number above 0, else the constructor throws a `RangeError`.
   *
   * The history keeps at most 200 entries and this many charged bytes. An entry is never kept
   * in part. A transaction whose entry would pass the limit on either stack, now or after later
   * undo and redo steps, is refused with `history-limit`, and nothing changes. When a new entry,
   * or an entry that undo or redo moves to the other stack, passes a limit, the oldest undo
   * entries are dropped first, then the farthest redo entries. Normally the entry that just
   * moved stays, so the next undo or redo is available, and each entry that commits can be
   * undone and redone within the limit.
   *
   * Two exceptions drop an entry that the history kept:
   *
   * - The undo of the edit that created the shared string table removes the table, so that
   *   entry holds, after its undo, the items that later edits appended, which their undos keep.
   *   Each later edit adds its items to that charge. When the charge passes the limit, the edit
   *   drops that entry and the older undo entries as the oldest, before it commits.
   * - The limit never refuses an undo or a redo. If a moved entry holds more than its charge at
   *   commit and no longer fits, the step applies. Then the history drops that entry, which
   *   cannot be undone or redone again, and the entries beyond it on the stack that it would
   *   join, which no longer apply without it.
   *
   * The charge of an entry estimates the heap bytes that it holds and the workbook does not
   * share: row elements of an earlier revision, earlier parts after a structural, merge, width
   * or format edit, and its label, selections and reference edit. Content that both revisions
   * share is not charged, and content that several ops of the entry hold is charged once, so
   * entries that edit the same rows are charged for what each one replaced. The estimate counts
   * elements, attributes, text, strings and lists by a fixed model, times 1.25. It is not a
   * measured size, and a runtime can retain more.
   */
  readonly historyByteLimit?: number;
}

/** Whether every named part holds the same content in `a` and `b` (bytes by identity). */
function sameParts(a: XlsxPackage, b: XlsxPackage, names: readonly string[]): boolean {
  return names.every((name) => {
    const x = a.parts.get(name);
    const y = b.parts.get(name);
    if (!x || !y) return x === y;
    if (x.kind === 'xml' && y.kind === 'xml') return sameNode(x.xml.root, y.xml.root);
    return x.kind === 'binary' && y.kind === 'binary' && x.bytes === y.bytes;
  });
}

/** Part names whose part object differs between two packages. */
export function changedParts(a: XlsxPackage, b: XlsxPackage): string[] {
  const out: string[] = [];
  for (const [name, part] of b.parts) if (a.parts.get(name) !== part) out.push(name);
  for (const name of a.parts.keys()) if (!b.parts.has(name)) out.push(name);
  return out;
}

/** The stores that `createSaveCopyStore` made. */
const SAVE_COPY_STORES = new WeakSet<WorkbookDocumentStore>();

/** A refusal of an op that the store cannot take, with its reason. */
const refusedOp = (detail: string): TransactResult => ({
  ok: false,
  rejection: { code: 'bad-value', detail },
});

/**
 * A disposable save-copy store over a pinned package (`createSaveCopyStore`). Its `transact` takes
 * one cached results write (`cachedResultsWrite`) and nothing else, outside the history. Its
 * `package` after the write is the package to serialize, and `saveCopy()` gives the same package.
 *
 * @public
 */
export interface SaveCopyStore {
  /** The pinned package, then the package with the committed write. */
  readonly package: XlsxPackage;
  /** 0, then 1 after a write that changed the package. A store takes no write after that one. */
  readonly revision: number;
  /** The package to serialize: {@link SaveCopyStore.package}. */
  saveCopy(): XlsxPackage;
  /**
   * Write the cached results and flags, checked against the pinned package, and check the touched
   * parts. A refusal changes nothing. `baseRevision` and `label` are the only options it reads.
   */
  transact(
    ops: readonly [CachedResultsWrite],
    options?: Pick<TransactOptions, 'baseRevision' | 'label'>
  ): TransactResult;
}

/**
 * A disposable save-copy store over `pkg`, a pinned package that it shares and never changes:
 * each part that a write does not touch stays the same object. Discard it after the save.
 *
 * @public
 */
export function createSaveCopyStore(pkg: XlsxPackage): SaveCopyStore {
  const store = new WorkbookDocumentStore(pkg);
  SAVE_COPY_STORES.add(store);
  return store as unknown as SaveCopyStore;
}

/** The transactional document store of one workbook. */
export class WorkbookDocumentStore {
  #pkg: XlsxPackage;
  readonly #openedParts: ReadonlySet<string>;
  /** The opened package, kept only when it holds a pivot cache definition part. */
  readonly #opened: XlsxPackage | undefined;
  readonly #filterRows = new FilterBaseline();
  readonly #filterPages = new TableFilterPages();
  /** The save copy of the current package, cleared at each package replacement. */
  #saveCopy: { readonly from: XlsxPackage; readonly copy: XlsxPackage } | undefined;
  #revision = 0;
  #undo: HistoryEntry[] = [];
  #redo: HistoryEntry[] = [];
  /** The charged bytes of the undo and redo entries together. */
  #historyBytes = 0;
  readonly #historyByteLimit: number;
  /**
   * The most that each undo entry that created the shared string table holds on the redo stack
   * after any number of moves (`largestRedo`), with the items that later edits appended
   * (`#reserveSharedStrings`).
   */
  #tableRedo = new WeakMap<HistoryEntry, number>();
  readonly #known = new KnownCharge();
  #listeners = new Set<(change: StoreChange) => void>();
  #axisEdits = 0;
  #sheetEdits = new Map<string, number>();
  #orderEdits = 0;

  constructor(pkg: XlsxPackage, options: WorkbookDocumentStoreOptions = {}) {
    // Only an omitted limit takes the default: `null` and every other value are checked.
    const limit =
      options.historyByteLimit === undefined
        ? defaultHistoryByteLimit(HISTORY_BYTES_STANDALONE)
        : options.historyByteLimit;
    if (typeof limit !== 'number' || !Number.isFinite(limit) || limit <= 0)
      throw new RangeError('historyByteLimit is a finite number above 0');
    this.#historyByteLimit = limit;
    this.#pkg = pkg;
    this.#openedParts = partNamesOf(pkg);
    this.#opened = holdsPivotCache(pkg) ? pkg : undefined;
  }

  /** Clears both history stacks. */
  #clearHistory(): void {
    this.#undo = [];
    this.#redo = [];
    this.#historyBytes = 0;
    this.#known.clear();
    if (typeof __XLSX_SHIPPING__ === 'undefined') noteHistory(this, 0, 0, 0);
  }

  /**
   * Drops entries until the history is within its limits: the oldest undo entries first, then
   * the farthest redo entries. `keep` is the entry that just moved or was added; it is never
   * dropped, and its own charge is within the byte limit. `dropped` counts the entries that the
   * caller dropped before.
   */
  #fitHistory(keep: HistoryEntry | undefined, dropped = 0): void {
    let evicted = dropped;
    const over = () =>
      this.#historyBytes > this.#historyByteLimit || this.#undo.length > HISTORY_LIMIT;
    while (over() && this.#undo.length > 0 && this.#undo[0] !== keep) {
      this.#historyBytes -= this.#undo.shift()!.charge;
      evicted += 1;
    }
    while (
      this.#historyBytes > this.#historyByteLimit &&
      this.#redo.length > 0 &&
      this.#redo[0] !== keep
    ) {
      this.#historyBytes -= this.#redo.shift()!.charge;
      evicted += 1;
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      noteHistory(this, this.#historyBytes, this.#undo.length + this.#redo.length, evicted);
  }

  /**
   * Adds the items that a new edit appends to the shared string table of `after` to the redo
   * charge of each undo entry that created the table (`#tableRedo`): that undo removes the
   * table, so its redo entry holds the table with those items, which the undos of later edits
   * keep. When that charge passes the byte limit, the entry and the older undo entries are
   * dropped now, as the oldest, and not at a later undo; it returns how many. So each undo and
   * redo that the store reports stays within the limit.
   */
  #reserveSharedStrings(after: XlsxPackage): number {
    let growth: number | undefined;
    for (let i = this.#undo.length - 1; i >= 0; i -= 1) {
      const e = this.#undo[i]!;
      const redo = this.#tableRedo.get(e);
      if (redo === undefined) continue;
      growth ??= sharedStringsGrowth(this.#pkg, after);
      if (growth === 0) return 0;
      this.#tableRedo.set(e, redo + growth);
      if (redo + growth <= this.#historyByteLimit) continue;
      const gone = this.#undo.splice(0, i + 1);
      for (const g of gone) this.#historyBytes -= g.charge;
      return gone.length;
    }
    return 0;
  }

  /** The refusal of an entry whose own charge, in either direction, passes the limit. */
  #tooLarge(charge: number): TransactResult {
    return {
      ok: false,
      rejection: {
        code: 'history-limit',
        detail: `the undo entry needs about ${charge} bytes, and the history keeps at most ${this.#historyByteLimit}`,
      },
    };
  }

  /** The current package. Reference-stable until the next commit. */
  get package(): XlsxPackage {
    return this.#pkg;
  }

  /**
   * The package that a save writes: the current package, with `@invalid="1"` on each pivot cache
   * whose source an edit of the session can have changed (`x:pivotCacheDefinition`,
   * `CT_PivotCacheDefinition`, ECMA-376 Part 1, 18.10.1.67). The same object as {@link package}
   * when there is nothing to flag: a workbook with no pivot cache, a package with the content
   * that the store opened, or a cache that is already flagged. The live package, the revision,
   * and the history do not change, and the copy is kept until the next commit.
   *
   * Throws when a cache that needs the flag cannot be written and checked, so a save writes
   * nothing rather than a part that it could not check.
   */
  saveCopy(): XlsxPackage {
    const pkg = this.#pkg;
    if (SAVE_COPY_STORES.has(this) || !this.#opened || pkg === this.#opened) return pkg;
    if (this.#saveCopy?.from === pkg) return this.#saveCopy.copy;
    const copy = pivotSaveCopy(pkg, this.#opened);
    this.#saveCopy = { from: pkg, copy };
    return copy;
  }

  /** Monotonic revision, bumped by every commit (including undo and redo). */
  get revision(): number {
    return this.#revision;
  }

  /**
   * How many committed edits can have changed what a formula that names `sheets` refers to: each
   * insert or delete of rows or columns, and each rename, move, or delete of a sheet of `sheets`.
   * With `span`, for a formula with a reference across a span of sheets (`Jan:Mar!A1`), each add,
   * rename, move, or delete of any sheet counts: the span can then hold other sheets, and the
   * formula does not name them. An undo and a redo of such an edit count too, so the number never
   * goes back.
   */
  referenceEdits(sheets: readonly string[], span = false): number {
    let count = this.#axisEdits + (span ? this.#orderEdits : 0);
    for (const name of sheets) count += this.#sheetEdits.get(sheetNameKey(name)) ?? 0;
    return count;
  }

  #countReferenceEdit(edit: ReferenceEdit | undefined): void {
    if (!edit) return;
    if (edit.axis) this.#axisEdits += 1;
    if (edit.order) this.#orderEdits += 1;
    for (const name of new Set(edit.sheets.map(sheetNameKey)))
      this.#sheetEdits.set(name, (this.#sheetEdits.get(name) ?? 0) + 1);
  }

  static {
    // The depths for the connected editor, the newest undo entry for the notice of a replaced
    // formula, and the next steps for the notice of a paste, read through a module that no entry
    // exports.
    setHistoryDepthReader(
      (store) => ({
        undo: store.#undo.length,
        redo: store.#redo.length,
        limit: HISTORY_LIMIT,
        newest: store.#undo.at(-1)?.id,
      }),
      (store) => ({
        undo: store.#undo[store.#undo.length - 1]?.selectionAfter,
        redo: store.#redo[store.#redo.length - 1]?.selectionAfter,
      })
    );
  }

  /**
   * Read one page of distinct stored text values and counts from a table column. It reads at most
   * 100,000 records and 10,000 distinct texts, and gives at most 1,000 items per page. It changes
   * nothing, so it also reads a protected worksheet.
   */
  tableFilterItems(request: TableFilterItemsRequest): FilterRead<TableFilterItems> {
    return this.#filterPages.read(this.#pkg, request, this.#filterRows);
  }

  /**
   * Read the table rows that do not show (a hidden flag, or a row height of 0) and the reasons
   * that this session can prove. It reads at most 100,000
   * records and gives at most 1,000 rows per page. It changes nothing, so it also reads a
   * protected worksheet.
   */
  tableRowVisibility(
    request: { readonly sheet: string; readonly table: string } & FilterPage
  ): FilterRead<TableRowVisibility> {
    return tableRowVisibility(this.#pkg, request, this.#filterRows, this.#filterPages);
  }

  /**
   * Read the filter that a worksheet has and the records that do not show, with the reasons that
   * this session can prove. Use it before `sortWorksheetFilter`, which moves hidden records only after
   * a confirmation. It gives at most 1,000 rows per page. It changes nothing, so it also reads a
   * protected worksheet.
   */
  worksheetRowVisibility(
    request: { readonly sheet: string } & FilterPage
  ): FilterRead<WorksheetRowVisibility> {
    return worksheetRowVisibility(this.#pkg, request, this.#filterRows, this.#filterPages);
  }

  /**
   * Read the distinct texts and blanks of one column of the filter that a worksheet has, with
   * counts, as {@link tableFilterItems} does for a table. It gives at most 1,000 entries per page.
   */
  worksheetFilterItems(request: WorksheetFilterItemsRequest): FilterRead<TableFilterItems> {
    return worksheetFilterItems(this.#pkg, request, this.#filterRows, this.#filterPages);
  }

  get canUndo(): boolean {
    return this.#undo.length > 0;
  }

  get canRedo(): boolean {
    return this.#redo.length > 0;
  }

  /**
   * The selection before the entry that {@link undo} reverts next, as a copy, or null when its
   * transaction supplied none. A host restores it after the undo.
   */
  selectionForUndo(): HistorySelection | null {
    const s = this.#undo[this.#undo.length - 1]?.selectionBefore;
    return s ? frozenSelection(s) : null;
  }

  /** The label of the entry that {@link undo} reverts next (`renameSheet`), or null. */
  labelForUndo(): string | null {
    return this.#undo[this.#undo.length - 1]?.label ?? null;
  }

  /** The label of the entry that {@link redo} applies next, or null. */
  labelForRedo(): string | null {
    return this.#redo[this.#redo.length - 1]?.label ?? null;
  }

  /**
   * The sheet of the entry that {@link undo} reverts next, or null when it names none. For a
   * rename, it is the name of the sheet before the rename: the name that the undo gives back.
   */
  sheetForUndo(): string | null {
    return this.#undo[this.#undo.length - 1]?.sheet ?? null;
  }

  /**
   * The sheet of the entry that {@link redo} applies next, or null when it names none. For a
   * rename, it is the name of the sheet before the rename, as {@link sheetForUndo} gives.
   */
  sheetForRedo(): string | null {
    return this.#redo[this.#redo.length - 1]?.sheet ?? null;
  }

  /**
   * The selection after the entry that {@link redo} applies next, as a copy, or null when its
   * transaction supplied none. A host restores it after the redo.
   */
  selectionForRedo(): HistorySelection | null {
    const s = this.#redo[this.#redo.length - 1]?.selectionAfter;
    return s ? frozenSelection(s) : null;
  }

  /** Validate ops, and the parts they leave, without committing. */
  dryRun(ops: readonly WorkbookOp[]): TransactResult {
    const misplaced = this.#misplacedOp(ops);
    if (misplaced) return misplaced;
    const r = this.#stage(ops, false);
    return r.ok ? { ok: true, revision: this.#revision } : r;
  }

  #stage(
    ops: readonly HistoryOp[],
    history: boolean
  ):
    | {
        readonly ok: true;
        readonly pkg: XlsxPackage;
        readonly parts: string[];
        readonly inverse: readonly HistoryOp[];
        readonly effects: readonly WorkbookOp[];
      }
    | { readonly ok: false; readonly rejection: OpRejection } {
    const baseline = this.#filterRows;
    const r = applyOps(this.#pkg, ops, history, { parts: this.#openedParts, baseline });
    if (!r.ok) return r;
    const parts = changedParts(this.#pkg, r.pkg);
    const violation = touchedPartViolation(this.#pkg, r.pkg, parts, history);
    if (violation) return { ok: false, rejection: { code: 'invalid-part', detail: violation } };
    const table = history ? undefined : tableGuardRejection(this.#pkg, r.pkg, parts);
    if (table) return { ok: false, rejection: table };
    return { ok: true, pkg: r.pkg, parts, inverse: r.inverse, effects: r.effects };
  }

  /**
   * The refusal of a `WorkbookOp` on a save-copy store, and of the cached results write anywhere
   * else, or undefined.
   */
  #misplacedOp(ops: readonly unknown[]): TransactResult | undefined {
    if (ops.some(namesCachedResults))
      return refusedOp('a cached results write comes from cachedResultsWrite, alone in transact');
    if (SAVE_COPY_STORES.has(this) && ops.length > 0)
      return refusedOp('a save-copy store takes only a cached results write');
    return undefined;
  }

  /**
   * Apply ops atomically and publish one change. A save-copy store (`createSaveCopyStore`) takes
   * only one cached results write (`cachedResultsWrite`), which every other store refuses.
   */
  transact(ops: readonly WorkbookOp[], options: TransactOptions = {}): TransactResult {
    const origin = options.origin ?? 'user';
    if (options.baseRevision !== undefined && options.baseRevision !== this.#revision)
      return {
        ok: false,
        rejection: {
          code: 'stale-revision',
          detail: `the ops were read at revision ${options.baseRevision}, and the store is at ${this.#revision}`,
        },
      };
    // The internal write is not a `WorkbookOp`: only a `SaveCopyStore` passes it.
    const first: unknown = ops[0];
    if (ops.length === 1 && madeCachedResults(first))
      return this.#writeCachedResults(first, options);
    const misplaced = this.#misplacedOp(ops);
    if (misplaced) return misplaced;
    // Inverse ops come only from the history: a caller cannot write parts or rows through them.
    const r = ops.length === 0 ? null : this.#stage(ops, false);
    if (r && !r.ok) return r;
    // The history names sheets by name: a name that is not a worksheet of the workbook would
    // send a host to a sheet that does not exist.
    const unknown = unknownHistorySheet(this.#pkg, r?.pkg ?? this.#pkg, options);
    if (unknown !== undefined)
      return {
        ok: false,
        rejection: {
          code: 'unknown-sheet',
          detail: `${JSON.stringify(unknown)} is not a worksheet`,
        },
      };
    if (!r) return { ok: true, revision: this.#revision };
    // A transaction that changes nothing commits nothing: no revision and no history entry.
    if (r.pkg === this.#pkg) return { ok: true, revision: this.#revision };
    const records = options.recordsHistory ?? origin === 'user';
    const references = referenceEditOf(ops);
    const meta = {
      ...(references ? { references } : {}),
      ...(options.label ? { label: options.label } : {}),
      ...selectionsOf(
        options.selectAfter ? { ...options, selectionAfter: options.selectAfter(r.pkg) } : options
      ),
    };
    // The charge of the new entry on both stacks, before anything changes. An entry that the
    // history cannot keep complete as an undo entry, or after later undo and redo steps, is
    // refused: so each entry that commits can be undone and redone within the limit, except for
    // the two drops that `historyByteLimit` names.
    const charge = records ? inverseCharge(r.inverse, r.pkg, meta) : undefined;
    if (charge && largest(charge) > this.#historyByteLimit) return this.#tooLarge(largest(charge));
    this.#countReferenceEdit(references);
    if (charge) {
      const entry: HistoryEntry = {
        id: {},
        inverse: r.inverse,
        charge: charge.undo,
        ...meta,
      };
      for (const e of this.#redo) this.#historyBytes -= e.charge;
      this.#redo = [];
      const dropped = this.#reserveSharedStrings(r.pkg);
      this.#undo.push(entry);
      if (holdsSharedStrings(r.inverse, r.pkg)) this.#tableRedo.set(entry, largestRedo(charge));
      this.#historyBytes += entry.charge;
      this.#fitHistory(entry, dropped);
      this.#known.keep(r.pkg, entry.id, charge);
    } else {
      // Older inverse ops do not apply on top of a change that has no inverse in the history.
      this.#clearHistory();
    }
    return this.#publish(r.pkg, origin, r.parts, [...ops, ...r.effects], options.label);
  }

  /**
   * The cached results write of a save-copy store: the results, checked against the pinned
   * package, then the touched part checks. Outside the history, with no stale flag and no chain
   * drop (`cached-results.ts`).
   */
  #writeCachedResults(write: CachedResultsWrite, options: TransactOptions): TransactResult {
    if (!SAVE_COPY_STORES.has(this))
      return refusedOp('a cached results write applies only to a save-copy store');
    if (options.recordsHistory === true)
      return refusedOp('a cached results write enters no history');
    if (options.selectionBefore || options.selectionAfter || options.sheet !== undefined)
      return refusedOp('a cached results write keeps no selection');
    // One committed write: a store at revision 1 holds the package to save, so a later write is
    // refused, with or without `baseRevision`.
    if (this.#revision !== 0)
      return {
        ok: false,
        rejection: {
          code: 'stale-revision',
          detail: `a save-copy store takes one committed write, and it is at revision ${this.#revision}`,
        },
      };
    const r = applyCachedResults(this.#pkg, write.results);
    if (!r.ok) return r;
    if (r.pkg === this.#pkg) return { ok: true, revision: this.#revision };
    const parts = changedParts(this.#pkg, r.pkg);
    const violation = touchedPartViolation(this.#pkg, r.pkg, parts, false);
    if (violation) return { ok: false, rejection: { code: 'invalid-part', detail: violation } };
    this.#clearHistory();
    return this.#publish(r.pkg, 'system', parts, [], options.label);
  }

  /**
   * Undo the newest history entry. When its inverse no longer applies, the store clears both
   * stacks, because no older entry can apply either, and returns the reason.
   */
  undo(): TransactResult {
    return this.#step(this.#undo, this.#redo, 'undo');
  }

  /** Redo the newest undone entry, with the same refusal rule as {@link undo}. */
  redo(): TransactResult {
    return this.#step(this.#redo, this.#undo, 'redo');
  }

  #step(from: HistoryEntry[], to: HistoryEntry[], origin: 'undo' | 'redo'): TransactResult {
    const entry = from[from.length - 1];
    if (!entry)
      return {
        ok: false,
        rejection: { code: `nothing-to-${origin}`, detail: `nothing to ${origin}` },
      };
    const r = this.#stage(entry.inverse, true);
    if (!r.ok) {
      this.#clearHistory();
      return r;
    }
    // The moved entry holds new inverse ops: it gets its charge again. Its charge is the later
    // weight that the entry was admitted with. The limit never refuses a step: an entry that holds
    // more than that and no longer fits is dropped, with the entries beyond it on the stack that it
    // would join, which no longer apply without it. It keeps its identity (`historyDepth`) and its
    // frozen selections, and copies none: `selectionAfter` names the step on both stacks
    // (`historySteps`).
    const { inverse, charge: held, ...meta } = entry;
    const step = { inverse: r.inverse, after: r.pkg, meta };
    const known = this.#known.moved(this.#pkg, entry.id, step);
    // A new charge reads the undo walk only: what the moved entry holds. The redo of the entry that
    // created the shared string table reads the redo walk too, for `#tableRedo`.
    const table = origin === 'redo' && holdsSharedStrings(r.inverse, r.pkg);
    const full = known ?? (table ? inverseCharge(r.inverse, r.pkg, meta) : undefined);
    const charge = movedCharge(full ?? inverseCharge(r.inverse, r.pkg, meta, true));
    from.pop();
    this.#historyBytes -= held;
    if (charge.undo > this.#historyByteLimit) {
      const dropped = to.length + 1;
      for (const e of to) this.#historyBytes -= e.charge;
      to.length = 0;
      this.#fitHistory(undefined, dropped);
    } else {
      const moved: HistoryEntry = { inverse: r.inverse, charge: charge.undo, ...meta };
      if (table) this.#tableRedo.set(moved, largestRedo(full!));
      to.push(moved);
      this.#historyBytes += moved.charge;
      this.#fitHistory(moved);
    }
    this.#known.keep(r.pkg, entry.id, full);
    // A step that leaves every part as it was moves the entry and publishes nothing: no
    // revision, so a host's unsaved check stays true to the content. The store keeps the new
    // package, equal in content, so the moved entry's inverse applies to the nodes it names.
    // A reader that still holds the old package, or references read at this revision, stays
    // valid: every part holds the same content, so each cell reference names the same cell,
    // and no listener runs, because nothing that a listener reads has changed.
    if (sameParts(this.#pkg, r.pkg, r.parts)) {
      carryRowFacts(r.pkg, r.parts);
      this.#replacePackage(r.pkg);
      return { ok: true, revision: this.#revision };
    }
    this.#countReferenceEdit(entry.references);
    return this.#publish(r.pkg, origin, r.parts, [...inverse, ...r.effects], entry.label);
  }

  /**
   * Replace the current package. The save copy of the previous package is dropped here, so a
   * later commit does not keep it, its source package, or its written cache parts alive.
   */
  #replacePackage(pkg: XlsxPackage): void {
    this.#pkg = pkg;
    this.#saveCopy = undefined;
  }

  /** Subscribe to committed changes. Returns the unsubscribe function. */
  subscribe(listener: (change: StoreChange) => void): () => void {
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  #publish(
    pkg: XlsxPackage,
    origin: TransactOrigin,
    parts: readonly string[],
    ops: readonly HistoryOp[],
    label: string | undefined
  ): TransactResult {
    const fromRevision = this.#revision;
    // The facts of the changed rows, while the row deltas still reach the previous revision.
    carryRowFacts(pkg, parts);
    this.#replacePackage(pkg);
    this.#revision += 1;
    const change: StoreChange = {
      fromRevision,
      toRevision: this.#revision,
      origin,
      parts,
      ops,
      ...(label ? { label } : {}),
    };
    for (const listener of [...this.#listeners]) {
      try {
        listener(change);
      } catch (error) {
        reportListenerError(error);
      }
    }
    return { ok: true, revision: this.#revision };
  }
}
