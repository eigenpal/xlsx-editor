// The outcome of one route dispatch, from independent evidence only: the toolbar slot as the
// document shows it, the content revision before and after, the refusal in the snapshot, the
// network requests, and the target cell as the saved bytes hold it (`inspect.ts`). The check
// never reads the outcome from the code path that it exercises.

import type { CellFacts } from './inspect.ts';
import type { SetupEdit } from './page/probe.ts';
import type { OutcomeCode } from './types.ts';

/** What the dispatch was meant to do. */
export type Intent = 'toggle-bold' | 'undo' | 'redo' | 'save';

/** The slot as the document shows it, for a toolbar route. */
export interface SlotView {
  /** The number of elements with the slot ID in the toolbar. */
  readonly count: number;
  readonly visible: boolean;
  readonly enabled: boolean;
}

/** The facts that decide the outcome. */
export interface Observation {
  readonly intent: Intent;
  /** Null for a key route. */
  readonly slot: SlotView | null;
  readonly revisionBefore: number;
  readonly revisionAfter: number;
  /** The refusal code in the snapshot after the dispatch. */
  readonly refusal: string | null;
  /** Whether a cell editor was open after the dispatch, before the evidence was read. */
  readonly editing: boolean;
  /** Network requests from dispatch to settle, and whether the context was offline. */
  readonly requests: number;
  readonly offline: boolean;
  /** The target cell in the bytes saved before the dispatch. */
  readonly before: CellFacts;
  /** The target cell in the bytes that the assertion reads, and the revision of those bytes. */
  readonly after: CellFacts;
  readonly afterRevision: number;
  /** Whether every cell other than the target is the same in the bytes before and after. */
  readonly untouched: boolean;
  /**
   * For an undo, the target before the setup edit. For a redo, the target after the setup edit.
   * Null for the other intents.
   */
  readonly reference: CellFacts | null;
  /** For a save: the delivered bytes read, at their revision, or null when none came. */
  readonly delivered: { readonly cell: CellFacts; readonly revision: number } | null;
}

const same = (a: CellFacts, b: CellFacts): boolean =>
  a.value === b.value && a.bold === b.bold && a.italic === b.italic;

/** The outcome code of one dispatch. The order of the tests is the order of their evidence. */
export function outcomeOf(o: Observation): OutcomeCode {
  if (o.slot) {
    if (o.slot.count === 0) return 'absent';
    if (o.slot.count > 1) return `slot-count:${o.slot.count}`;
    if (!o.slot.visible) return 'hidden';
  }
  if (o.offline && o.requests > 0) return 'unexpected-requests';
  if (o.editing) return 'edit-opened';
  if (o.afterRevision !== o.revisionAfter) return 'stale';
  const moved = o.revisionAfter - o.revisionBefore;
  if (moved > 1) return 'duplicate';
  if (moved < 0) return 'wrong-change';
  if (!o.untouched) return 'wrong-change';
  if (o.intent === 'save') {
    if (moved !== 0 || !same(o.before, o.after)) return 'wrong-change';
    if (o.delivered) {
      if (o.delivered.revision !== o.revisionAfter) return 'stale';
      return same(o.delivered.cell, o.after) ? 'saved' : 'wrong-change';
    }
    if (o.slot && !o.slot.enabled) return 'disabled';
    return o.refusal ? `refused:${o.refusal}` : 'no-effect';
  }
  if (moved === 0) {
    if (!same(o.before, o.after)) return 'wrong-change';
    if (o.slot && !o.slot.enabled) return 'disabled';
    return o.refusal ? `refused:${o.refusal}` : 'no-effect';
  }
  if (o.intent === 'toggle-bold') {
    const toggled =
      o.after.bold !== o.before.bold &&
      o.after.italic === o.before.italic &&
      o.after.value === o.before.value;
    return toggled ? 'applied' : 'wrong-change';
  }
  // A history step must change the target back to the reference: a revision that moves while
  // the target stays proves no step.
  if (!o.reference) return 'wrong-change';
  if (same(o.before, o.after) || !same(o.after, o.reference)) return 'wrong-change';
  return o.intent === 'undo' ? 'reverted' : 'reapplied';
}

/** The cells of one save, by reference. */
export type SheetCells = ReadonlyMap<string, CellFacts>;

/** The references of the cells that differ between two saves, a cell absent from one included. */
export function changedCells(a: SheetCells, b: SheetCells): string[] {
  const refs = new Set([...a.keys(), ...b.keys()]);
  const none: CellFacts = { value: null, xf: 0, bold: false, italic: false };
  return [...refs].filter((r) => !same(a.get(r) ?? none, b.get(r) ?? none)).sort();
}

/**
 * Why a setup edit did not do exactly what its object says, or null. `pre` and `post` are every
 * cell of the saves before and after the edit, and their revisions.
 */
export function setupFault(
  edit: SetupEdit,
  pre: { readonly cells: SheetCells; readonly revision: number },
  post: { readonly cells: SheetCells; readonly revision: number }
): string | null {
  if (post.revision !== pre.revision + 1) return 'setup-revision';
  const changed = changedCells(pre.cells, post.cells);
  const target = edit.target.ref;
  if (changed.length !== 1 || changed[0] !== target) return 'setup-changed-other-cells';
  const a = pre.cells.get(target)!;
  const b = post.cells.get(target)!;
  if (edit.kind === 'toggle-bold')
    return b.bold !== a.bold && b.italic === a.italic && b.value === a.value
      ? null
      : 'setup-wrong-edit';
  return b.value === edit.value && b.bold === a.bold && b.italic === a.italic
    ? null
    : 'setup-wrong-edit';
}

/** Why a history step of the setup did not bring back every cell of `expected`, or null. */
export function restoreFault(expected: SheetCells, now: SheetCells): string | null {
  return changedCells(expected, now).length === 0 ? null : 'setup-not-restored';
}
