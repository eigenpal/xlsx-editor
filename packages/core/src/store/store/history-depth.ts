// The depths of the undo and redo stacks of a `WorkbookDocumentStore`, for the connected editor:
// it projects its waiting undo, redo and edit commands over them (`connected-history.ts`). Not
// on any entry, so the public store keeps its members. The class sets the reader once, in its
// static block, as `axis.ts` does for its readers.
import type { WorkbookDocumentStore } from './document-store.ts';

/** The entries of each stack, and the most entries that the undo stack keeps. */
export interface HistoryDepth {
  readonly undo: number;
  readonly redo: number;
  readonly limit: number;
}

let read: ((store: WorkbookDocumentStore) => HistoryDepth) | undefined;

/** @internal Set by `WorkbookDocumentStore` once. */
export function setHistoryDepthReader(
  reader: (store: WorkbookDocumentStore) => HistoryDepth
): void {
  read ??= reader;
}

/** @internal The depths of `store`'s undo and redo stacks now. */
export function historyDepth(store: WorkbookDocumentStore): HistoryDepth {
  return read!(store);
}
