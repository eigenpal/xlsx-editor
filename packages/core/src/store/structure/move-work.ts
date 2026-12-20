// Work counters of the structural edits, for the metadata movement checks (change
// `workbook-table-editing`, task 4.1, work check `range.move`). A count is exact on every
// machine, a wall-clock limit is not. They follow the rule of the store work probe
// (`work-probe.ts`): a shipped build removes every call.
//
// Each call site guards its call, and every value that only a count reads, with
// `typeof __XLSX_SHIPPING__ === 'undefined'`. The package build defines `__XLSX_SHIPPING__` as
// `true`, so the branch is dead code that the minifier removes, and with it the only reference to
// this module. Tests run the sources, where the identifier is not defined, so the counters run.
// No entry point exports this module. The counters hold no workbook data, no names, and no
// references to tree nodes.
//
// They are apart from `work-probe.ts`, whose counters the action benches pin for each command:
// a structural edit of those benches does not change its pins.

// No statement at the top level calls a function, so a bundler drops the module when no call
// site is left.
const moveWork = {
  /**
   * References that a structural edit changed or removed: each reference of a formula text, a
   * defined name, a hyperlink location or a shared formula, and each range that `:` joins from
   * two cells (`moveTokens`); a range such as a merged range or a hyperlink `@ref` (`moveBox`);
   * and a drawing anchor corner (`drawing.ts`), also one in a deleted band, which goes to the
   * start of the band.
   */
  movedReferences: 0,
  /** References of the same kinds that a structural edit read and left as they were. */
  untouchedReferences: 0,
  /**
   * Structural ops refused before any write: by the sheet protection in `applyOps`, or by
   * `applyStructure` and its blockers.
   */
  refusedWrites: 0,
};

/** The name of one structural edit work counter. */
export type MoveWorkCounter = keyof typeof moveWork;

/** @internal Adds `units` to a counter. Call it only behind the build guard. */
export function countMoveWork(counter: MoveWorkCounter, units = 1): void {
  moveWork[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The structural edit work counters. Not on any entry. */
export function moveWorkTestRecorder(): {
  snapshot(): Readonly<Record<MoveWorkCounter, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...moveWork }),
    reset() {
      for (const k of Object.keys(moveWork) as MoveWorkCounter[]) moveWork[k] = 0;
    },
  };
}

/**
 * @internal Counts one refused write when `op` is a structural op of design D4 (an insert or a
 * delete of rows or columns): the sheet protection or `applyStructure` refused it before any
 * write. Call it only behind the build guard.
 */
export function countRefusedWrite(op: { readonly op: string }): void {
  if (
    op.op === 'insertRows' ||
    op.op === 'deleteRows' ||
    op.op === 'insertColumns' ||
    op.op === 'deleteColumns'
  )
    moveWork.refusedWrites += 1;
}
