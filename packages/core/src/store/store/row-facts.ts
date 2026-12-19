// Facts of a worksheet part that the store derives from the facts of the previous revision and
// the row delta of the write (change `workbook-action-performance`, task 2.2). A stable edit
// replaces a few rows, so a fact that is a sum over the rows changes only in those rows. The
// formula fact (`calc.ts#partHasFormula`) and the cell lists of the edit state
// (`clear-range.ts#blockedCells`, `clear-range.ts#masterCells` and `cells.ts#arrayRangesOf`)
// read each changed row once, and never the unchanged rows.
//
// The rule that makes this exact comes from the structure of the cell table: `x:sheetData`
// (`CT_SheetData`, ECMA-376 Part 1, 18.3.1.80) is a sequence of `x:row` elements, and each
// `x:row` (`CT_Row`, Part 1, 18.3.1.73) holds all the cell definitions of its row. So a cell
// belongs to exactly one row element, and a fact of a cell depends on its row element only.
//
// The row delta (`workbook/row-delta.ts`) names the previous revision and each changed row,
// with the row element before and after the write. Every other child of `x:sheetData` is the
// same node in both revisions. The rest of the part can differ, so a fact that reads it checks
// the other children of the root (`changedOutsideRows`). A fact is derived only from a cached
// fact of a revision that a chain of deltas reaches, at most `MAX_DELTA_CHAIN` steps back. In
// every other case, and when a step cannot prove the result, the owner builds the fact from
// the whole part again, as before: never a guess. The delta holds the previous revision
// weakly, so the store derives the cached facts when it adopts a new package
// (`row-fact-carry.ts`). A test recorder counts each outcome and reason, and a test compares
// each derived fact with a fresh build.

import type { Element, Node, XmlPart } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { attr } from '../package/query.ts';
import { MAX_COLS, MAX_ROWS, parseCellRef } from '../cell-ref.ts';
import { rowDeltaOf, type RowDelta, type RowDeltaMiss } from '../workbook/row-delta.ts';
import type { SheetIndex } from '../workbook/sheet-index.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The longest chain of row deltas that a derivation follows back to a cached fact. A
 * transaction of several ops leaves one revision for each op, and a reader asks only for the
 * last one. A longer chain builds the fact again, so the work of a derivation stays bounded.
 */
export const MAX_DELTA_CHAIN = 64;

/** The facts that derive from row deltas. */
export type RowFactName = 'formula' | 'blocked' | 'masters' | 'arrays';

/**
 * How a request for a fact ended: a cache hit, a derivation from a delta, or a build of the
 * whole part with its reason. `no-record`, `released` and `not-verified` come from the row
 * delta. `chain-limit` is a chain longer than `MAX_DELTA_CHAIN`. `unproven` is a step that
 * cannot prove its result, so the owner builds the fact again.
 */
export type RowFactOutcome = 'hit' | 'delta' | RowDeltaMiss | 'chain-limit' | 'unproven';

// The outcome counts for tests, keyed by fixed names. No statement at the top level calls a
// function.
const outcomes: Record<string, number> = {};

function noteOutcome(fact: RowFactName, outcome: RowFactOutcome): void {
  const key = `${fact}.${outcome}`;
  outcomes[key] = (outcomes[key] ?? 0) + 1;
}

/**
 * @internal The outcome of each request for a derived fact, keyed `<fact>.<outcome>`. Not on any
 * entry. A shipped build removes every call that counts.
 */
export function rowFactTestRecorder(): {
  /** A copy of the counts that are not zero. */
  snapshot(): Readonly<Record<string, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...outcomes }),
    reset() {
      for (const k of Object.keys(outcomes)) delete outcomes[k];
    },
  };
}

/**
 * Adds `units` to the work counter of a fact (`work-probe.ts`): its builds from the whole part,
 * its derivations from a row delta, or the cells or elements that it reads. Call it only behind
 * the build guard, so a shipped build holds no counter name.
 */
export function countFactWork(
  fact: RowFactName,
  kind: 'build' | 'delta' | 'visit',
  units = 1
): void {
  switch (fact) {
    case 'formula':
      countWork(
        kind === 'build'
          ? 'formulaScans'
          : kind === 'delta'
            ? 'formulaFactDeltas'
            : 'formulaScanElements',
        units
      );
      return;
    case 'blocked':
      countWork(
        kind === 'build'
          ? 'blockedCellsBuilds'
          : kind === 'delta'
            ? 'blockedCellsDeltas'
            : 'blockedCellsVisits',
        units
      );
      return;
    case 'masters':
      countWork(
        kind === 'build'
          ? 'masterCellsBuilds'
          : kind === 'delta'
            ? 'masterCellsDeltas'
            : 'masterCellsVisits',
        units
      );
      return;
    case 'arrays':
      countWork(
        kind === 'build'
          ? 'arrayRangesBuilds'
          : kind === 'delta'
            ? 'arrayRangesDeltas'
            : 'arrayRangesVisits',
        units
      );
  }
}

/** The row deltas of a part, as `workbook/row-delta.ts` gives them. Tests pass their own. */
export type RowDeltaSource = (next: XmlPart) => RowDelta | { readonly miss: RowDeltaMiss };

/** Why a fact is built from the whole part. */
export type RowFactRebuild = Exclude<RowFactOutcome, 'hit' | 'delta'>;

/**
 * The rows that a chain of deltas changed, 0-based, with the element that the last change of
 * each row left (undefined: removed). It holds row elements of the derived part only, so it
 * keeps no earlier revision alive.
 */
export type TouchedRows = ReadonlyMap<number, Element | undefined>;

/**
 * How one fact derives. `I` is the input that the caller gives with the part, such as its sheet
 * index, so the caller keeps the read of that input.
 */
export interface RowFactRule<T, I = undefined> {
  readonly name: RowFactName;
  /** The fact of the whole part, after `reason`: no cached fact could be derived. */
  build(part: XmlPart, reason: RowFactRebuild, input: I): T;
  /**
   * The fact of `next` after one delta from the fact of `delta.previous`, or undefined when the
   * step cannot prove it.
   */
  step(previous: T, delta: RowDelta, next: XmlPart): T | undefined;
  /**
   * Whether a derived fact holds for the part, with the rows that its deltas changed. Called
   * once for each derivation, with the input of the first read. Absent: every step proves its
   * result alone.
   */
  accept?(fact: T, touched: TouchedRows, input: I): boolean;
}

/** A derived fact that waits for its `accept` check at the first read. */
interface Pending<T> {
  readonly fact: T;
  readonly touched: TouchedRows;
}

/** The pending facts of each cache (`carryFact`). */
const pendingOf = new WeakMap<object, WeakMap<XmlPart, Pending<object>>>();

/**
 * The fact of a part: from the cache, derived from the cached fact of an earlier revision, or
 * built. The result is cached for the part, whose revision never changes.
 */
export function derivedFact<T extends object, I>(
  part: XmlPart,
  cache: WeakMap<XmlPart, T>,
  rule: RowFactRule<T, I>,
  input: I,
  deltas: RowDeltaSource = rowDeltaOf
): T {
  const hit = cache.get(part);
  if (hit) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') noteOutcome(rule.name, 'hit');
    return hit;
  }
  const pending = pendingOf.get(cache)?.get(part) as Pending<T> | undefined;
  let found = pending ?? resolveFact(part, cache, rule, deltas);
  if (typeof found === 'object' && rule.accept && !rule.accept(found.fact, found.touched, input))
    found = 'unproven';
  if (pending) pendingOf.get(cache)!.delete(part);
  if (typeof found === 'object') {
    if (typeof __XLSX_SHIPPING__ === 'undefined') noteOutcome(rule.name, pending ? 'hit' : 'delta');
    cache.set(part, found.fact);
    return found.fact;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') noteOutcome(rule.name, found);
  const built = rule.build(part, found, input);
  cache.set(part, built);
  return built;
}

/**
 * Derives the fact of a part that a write has just made, while the row delta still reaches the
 * previous revision: the delta holds that revision weakly, so a read after it is released builds
 * the whole fact again. A part with no cached fact to derive from is left as it is: it builds
 * nothing. A rule with an `accept` check keeps the fact pending until the first read, which
 * gives the input of the check, so this reads no input.
 */
export function carryFact<T extends object, I>(
  part: XmlPart,
  cache: WeakMap<XmlPart, T>,
  rule: RowFactRule<T, I>
): void {
  if (cache.has(part) || pendingOf.get(cache)?.has(part)) return;
  const found = resolveFact(part, cache, rule, rowDeltaOf);
  if (typeof found !== 'object') return;
  if (typeof __XLSX_SHIPPING__ === 'undefined') noteOutcome(rule.name, 'delta');
  if (!rule.accept) {
    cache.set(part, found.fact);
    return;
  }
  let pending = pendingOf.get(cache);
  if (!pending) pendingOf.set(cache, (pending = new WeakMap()));
  pending.set(part, found);
}

/**
 * The fact of a part derived from the cached fact of an earlier revision, with the rows that the
 * deltas changed, or the reason why it cannot be derived. A derivation follows the deltas back
 * to the newest revision with a cached fact, then applies each step in order.
 */
function resolveFact<T extends object, I>(
  part: XmlPart,
  cache: WeakMap<XmlPart, T>,
  rule: RowFactRule<T, I>,
  deltas: RowDeltaSource
): Pending<T> | RowFactRebuild {
  // Each delta with the revision that it made, newest first.
  const chain: { readonly delta: RowDelta; readonly next: XmlPart }[] = [];
  let at = part;
  let base: T | undefined;
  while (!base) {
    if (chain.length === MAX_DELTA_CHAIN) return 'chain-limit';
    const d = deltas(at);
    if ('miss' in d) return d.miss;
    chain.push({ delta: d, next: at });
    at = d.previous;
    base = cache.get(at);
  }
  chain.reverse();
  let fact: T | undefined = base;
  const touched = new Map<number, Element | undefined>();
  for (const { delta, next } of chain) {
    fact = wellFormedChanges(delta) ? rule.step(fact, delta, next) : undefined;
    if (!fact) return 'unproven';
    for (const c of delta.changes) touched.set(c.row - 1, c.after);
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countFactWork(rule.name, 'delta');
  return { fact, touched };
}

/**
 * The children of the root that differ between two revisions of a part, other than their first
 * `x:sheetData`, as pairs of the previous and next child at one place. Undefined when the roots
 * do not have the same number of children, or the first `x:sheetData` is not at the same place:
 * the delta then cannot be read alone. A row delta covers the rows of `x:sheetData` only, so a
 * fact that also reads the rest of the part checks each pair. It reads each child of the root
 * once.
 */
export function changedOutsideRows(
  previous: XmlPart,
  next: XmlPart
): readonly (readonly [Node, Node])[] | undefined {
  const a = previous.root.children;
  const b = next.root.children;
  if (a.length !== b.length) return undefined;
  const at = a.findIndex(isSheetData);
  if (at < 0 || b.findIndex(isSheetData) !== at) return undefined;
  const out: (readonly [Node, Node])[] = [];
  for (let i = 0; i < a.length; i += 1) if (i !== at && a[i] !== b[i]) out.push([a[i]!, b[i]!]);
  return out;
}

const isSheetData = (n: Node): boolean =>
  n.type === 'element' && n.ns === NS.x && n.local === 'sheetData';

/**
 * Whether the changes of a delta are in strictly ascending order of valid 1-based rows, and each
 * element that they name is an `x:row`. A derivation reads no other delta.
 */
export function wellFormedChanges(delta: RowDelta): boolean {
  let last = 0;
  for (const c of delta.changes) {
    if (!Number.isInteger(c.row) || c.row <= last || c.row > MAX_ROWS) return false;
    last = c.row;
    if (c.before && !isRowElement(c.before)) return false;
    if (c.after && !isRowElement(c.after)) return false;
  }
  return true;
}

const isRowElement = (el: Element): boolean => el.kind === 'row';

/** The 0-based column and element of each cell of a row, by the rule of the sheet index. */
export interface RowCell {
  readonly col: number;
  readonly el: Element;
}

/**
 * The cells of row element `rowEl` at 0-based row `row`, in document order, with the column of
 * each by the rule of the sheet index (`sheetIndex`): `@r`, or the column after the cell before
 * it. Undefined when a cell reference is unreadable, names another row, or does not ascend, so
 * the sheet index of the part records a problem for it. A sheet index with no problem places
 * every cell exactly here, which `cleanRows` checks for the derived part.
 */
export function cellsOfRow(row: number, rowEl: Element): readonly RowCell[] | undefined {
  const out: RowCell[] = [];
  let last = -1;
  for (const n of rowEl.children) {
    if (n.type !== 'element' || n.kind !== 'cell') continue;
    const ref = attr(n, 'r');
    let col = last + 1;
    if (ref !== undefined) {
      const at = parseCellRef(ref);
      if (!at || at.row !== row) return undefined;
      col = at.col;
    }
    if (col <= last || col >= MAX_COLS) return undefined;
    out.push({ col, el: n });
    last = col;
  }
  return out;
}

/**
 * Whether the sheet index of the derived part has no problem and holds, at each row that the
 * deltas changed, the element that the last change of that row left: a derived cell list is
 * then in the order of the index and holds the same cells as a build from it. The index of a
 * part with a problem keeps cells out of order or leaves cells out, so a derivation over it is
 * refused and the owner builds the list from the index.
 */
export function cleanRows(index: SheetIndex, touched: TouchedRows): boolean {
  if (index.problems.length > 0) return false;
  for (const [row, el] of touched) if (index.rows.get(row) !== el) return false;
  return true;
}
