/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal sequences of the retained history (server task 2.3; design section 5: "Keep a
// checkpoint before the oldest retained undo entry and replay the retained history to rebuild both
// stacks"). For each undo and redo entry that the store can still hold, the sequence of the
// command that created it. The journal promotes a new base only past the oldest one.
//
// The store does not list its entries. This mirror follows its documented rules: a recorded edit
// pushes an undo entry and clears the redo stack, an undo or a redo moves the top entry, and a
// stack that the store reports empty is empty. The store keeps at most 200 entries
// (`WorkbookDocumentStoreOptions.historyByteLimit`), dropping the oldest undo entries first, and
// the mirror drops them in the same order. The store can also drop old entries by its byte limit
// without a report: then the mirror holds an older sequence than the truth. That only delays a
// promotion, and the mirror never holds more than 200 entries.
import type { HistoryEffect } from './types';

/** The most entries that the store history keeps (`historyByteLimit` documentation of core). */
export const MAX_HISTORY_ENTRIES = 200;

export class HistorySequences {
  /** Creation sequences of the undo entries, oldest first. */
  #undo: number[] = [];
  /** Creation sequences of the redo entries, the farthest first. */
  #redo: number[] = [];

  /** Apply one committed command, then align with the stack states that the store reports. */
  apply(
    kind: 'edit' | 'undo' | 'redo',
    effect: HistoryEffect,
    sequence: number,
    stacks: { readonly canUndo: boolean; readonly canRedo: boolean }
  ): void {
    if (effect === 'added') {
      this.#redo = [];
      this.#undo.push(sequence);
    } else if (effect === 'moved') {
      const [from, to] = kind === 'undo' ? [this.#undo, this.#redo] : [this.#redo, this.#undo];
      const top = from.pop();
      if (top !== undefined) to.push(top);
    } else if (effect === 'cleared') {
      this.#undo = [];
      this.#redo = [];
    }
    while (this.#undo.length + this.#redo.length > MAX_HISTORY_ENTRIES) {
      if (this.#undo.length > 0) this.#undo.shift();
      else this.#redo.shift();
    }
    if (!stacks.canUndo) this.#undo = [];
    if (!stacks.canRedo) this.#redo = [];
  }

  /** The sequence of the oldest retained entry, or null when both stacks are empty. */
  retainedSince(): number | null {
    let oldest: number | null = null;
    for (const s of this.#undo) if (oldest === null || s < oldest) oldest = s;
    for (const s of this.#redo) if (oldest === null || s < oldest) oldest = s;
    return oldest;
  }

  get entries(): number {
    return this.#undo.length + this.#redo.length;
  }
}
