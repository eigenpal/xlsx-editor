// The depths of the undo and redo stacks of a `WorkbookDocumentStore`, for the connected editor:
// it projects its waiting undo, redo and edit commands over them (`connected-history.ts`). Also the
// identity of the newest undo entry, for facts that the editor keeps beside an entry: a step that
// changes no part moves its entry and publishes nothing, so a count of the changes loses it. Not
// on any entry, so the public store keeps its members. The class sets the reader once, in its
// static block, as `axis.ts` does for its readers.
//
// Also the steps that an undo and a redo move next, for the notice of a paste
// (`editor/paste-below-table.ts`), which comes back with the redo of that paste.
import type { HistorySelection, WorkbookDocumentStore } from './document-store.ts';

/** The entries of each stack, and the most entries that the undo stack keeps. */
export interface HistoryDepth {
  readonly undo: number;
  readonly redo: number;
  readonly limit: number;
}

/** The depths, and the identity of the newest undo entry, or undefined with none. */
export interface HistoryTop extends HistoryDepth {
  /** The same object while the entry moves between the stacks, and of no other entry. */
  readonly newest: object | undefined;
}

/**
 * The selection after the entry on top of each stack, as the entry keeps it and not as a copy. An
 * entry keeps that object through each undo and redo, so it names one step for as long as the
 * history can move it: a `WeakMap` over it drops what it holds with the entry. Undefined for an
 * empty stack, and for an entry with no such selection.
 */
export interface HistorySteps {
  readonly undo: HistorySelection | undefined;
  readonly redo: HistorySelection | undefined;
}

let read: ((store: WorkbookDocumentStore) => HistoryTop) | undefined;
let readSteps: ((store: WorkbookDocumentStore) => HistorySteps) | undefined;

/** @internal Set by `WorkbookDocumentStore` once. */
export function setHistoryDepthReader(
  reader: (store: WorkbookDocumentStore) => HistoryTop,
  steps: (store: WorkbookDocumentStore) => HistorySteps
): void {
  read ??= reader;
  readSteps ??= steps;
}

/** @internal The depths of `store`'s undo and redo stacks now, and its newest undo entry. */
export function historyDepth(store: WorkbookDocumentStore): HistoryTop {
  return read!(store);
}

/** @internal The steps that an undo and a redo of `store` move next. */
export function historySteps(store: WorkbookDocumentStore): HistorySteps {
  return readSteps!(store);
}
