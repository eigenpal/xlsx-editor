// The history of a connected editor as it will be once its waiting commands land. The mirror
// store applies each command only after its receipt (`connected-editor.ts`), so its undo and
// redo stacks lag behind the commands that the user already sent. One projection of the waiting
// commands over the depths of those stacks answers both questions: whether a new undo or redo is
// admitted, and whether the snapshot shows Undo and Redo as available. So the toolbar and the
// API agree, also while an edit, an undo or a redo waits.
//
// The rules follow the store (`WorkbookDocumentStore.transact`, `undo`, `redo`): an edit adds
// one undo entry and clears the redo entries; an undo moves one entry from undo to redo; a redo
// moves one back. A step with no entry changes nothing, as the writer then answers with no
// change. The undo stack keeps at most `limit` entries. The waiting commands are bounded
// (`MAX_PENDING_INPUTS`, `connection/inputs.ts`), so the projection is two bounded loops.

import type { HistoryDepth } from '../store/store/history-depth.ts';

/** The kind of a waiting command: only these change the history. */
export type HistoryCommand = 'edit' | 'undo' | 'redo';

/** A waiting command, and whether it can still end without effect (a cancel in flight). */
export interface WaitingCommand {
  readonly kind: HistoryCommand;
  readonly uncertain: boolean;
}

/** The undo and redo entries after the waiting commands land, in their order. */
export interface ProjectedHistory {
  readonly undo: number;
  readonly redo: number;
}

/**
 * The depths of `depth` after `waiting`, in order. A command whose outcome is not known yet
 * (`uncertain`) is counted both ways, and each depth is the smaller of the two, so a step is
 * admitted only when it holds whatever that command does. Only the command in flight can be
 * uncertain, so the two passes cover every outcome. Depths and a limit that are not integers of
 * at least 0 count as 0.
 */
export function projectHistory(
  depth: HistoryDepth,
  waiting: readonly WaitingCommand[]
): ProjectedHistory {
  const all = project(depth, waiting);
  if (!waiting.some((w) => w.uncertain)) return all;
  const known = project(
    depth,
    waiting.filter((w) => !w.uncertain)
  );
  return { undo: Math.min(all.undo, known.undo), redo: Math.min(all.redo, known.redo) };
}

function project(depth: HistoryDepth, waiting: readonly WaitingCommand[]): ProjectedHistory {
  const count = (n: number) => (Number.isInteger(n) && n > 0 ? n : 0);
  const limit = count(depth.limit);
  let undo = Math.min(count(depth.undo), limit);
  let redo = count(depth.redo);
  for (const { kind } of waiting) {
    if (kind === 'undo') {
      if (undo > 0) [undo, redo] = [undo - 1, redo + 1];
    } else if (kind === 'redo') {
      if (redo > 0) [undo, redo] = [Math.min(limit, undo + 1), redo - 1];
    } else [undo, redo] = [Math.min(limit, undo + 1), 0];
  }
  return { undo, redo };
}
