// Compose the immutable view that an adapter publishes after each command.
// This reads one mirror and its pinned calculation results. It never writes
// a calculated value to the workbook.
import type { NumberLocale } from '../cascade/index.ts';
import { formatCellRef } from '../store/index.ts';
import type { CellEditing } from './cell-editing.ts';
import type { ConditionalCut } from './conditional-cut.ts';
import { connectedValues } from './connected-values.ts';
import type { ShownGeneralText } from './decimal-selection.ts';
import { NO_SHEET_STATE, sheetState, type EditorSnapshot } from './editor-model.ts';
import type { Opened } from './opened-workbook.ts';
import { formulaHistory } from './formula-binding.ts';
import { pasteBelowTable } from './paste-below-table.ts';
import { selectionSqref } from './selection-ranges.ts';
import { selectionTotals } from './selection-totals.ts';
import { textEntryNotice } from './text-entries.ts';
import type { SheetView } from './surface-render.ts';
import { NO_WORKBOOK_STATE, connectedStale, workbookState } from './workbook-state.ts';

/** A key can publish the edit alone. A full publish reports the same draft steps. */
export function draftSnapshot(edits: CellEditing) {
  return {
    editText: edits.draft,
    editChanged: edits.changed,
    composing: edits.composing,
    formulaHistory: formulaHistory(edits),
  };
}

export function editorSnapshot(
  state: EditorSnapshot,
  patch: Partial<EditorSnapshot>,
  o: Opened | null,
  active: number,
  view: SheetView | undefined,
  edits: CellEditing,
  conditionalCut: ConditionalCut,
  numberLocale: NumberLocale,
  shown: () => ShownGeneralText | undefined
): EditorSnapshot {
  const entry = o?.index.sheets[active];
  const calculation = connectedStale(edits, o?.pkg, entry);
  // While a load runs, the old workbook's cell state shows nothing that a command reads.
  const loading = (patch.status ?? state.status) === 'loading';
  const results = loading ? undefined : connectedValues(edits.route, o, entry);
  const shows = o && view && entry && !loading;
  const sheet = shows
    ? sheetState(
        o,
        entry,
        view.selection,
        numberLocale,
        edits.pending,
        shown(),
        results,
        edits.route
      )
    : NO_SHEET_STATE;
  const history = historyState(o, edits);
  // After the history: that read finds a workbook that left the session's revision.
  const connectionNotice = entry
    ? edits.route?.notice?.(entry.name, calculation !== null)
    : undefined;
  // Whether one undo restores the last change now. An undo first cancels an open edit with changed
  // text, and a connected session must send it at once (`EditRoute.takesStepNow`).
  const undoes =
    history.canUndo &&
    (patch.mode ?? state.mode) !== 'view' &&
    !edits.changed &&
    !edits.composing &&
    (edits.route?.takesStepNow?.() ?? true);
  // Also while a load runs: a receipt can change the workbook that a failed pick keeps.
  const textEntry = textEntryNotice(edits, o, entry?.partName, numberLocale);
  return {
    ...state,
    sheets: o?.sheets ?? [],
    activeSheet: o ? active : -1,
    selection: view?.selection ?? null,
    selectionRef: view ? selectionSqref(view.selection) : null,
    ...conditionalCut.apply(sheet, o?.store, o?.index.sheets[active]?.partName),
    ...calculation,
    connectionNotice,
    // A disconnected editor must not inherit the previous route's status through ...state.
    resultsWithheld: edits.route
      ? edits.route.waiting() || !edits.route.useStoredValues()
      : undefined,
    textEntry: loading ? null : textEntry,
    // The typed text of an open edit can change them, so none show and no cell is read.
    selectionTotals:
      shows && !edits.changed
        ? selectionTotals(o.pkg, o.index, entry.partName, view.selection, numberLocale, results)
        : null,
    zoom: view?.zoom ?? 1,
    headings: view?.headings ?? true,
    editing: edits.editing,
    editSheet: edits.home?.index ?? null,
    editRef: edits.home && edits.cell ? formatCellRef(edits.cell) : null,
    ...draftSnapshot(edits),
    // A connected route admits a step on the history that its waiting commands leave, so the
    // toolbar shows Undo and Redo by the same projection (`connected-history.ts`).
    ...history,
    formulaReplacement:
      o && entry && !loading ? o.replacements.notice(entry.partName, undoes) : null,
    formulaCaution: o && entry && !loading ? o.cautions.notice(o.store, entry.partName) : null,
    revision: o?.store.revision ?? 0,
    ...(o ? workbookState(o.pkg, o.index) : NO_WORKBOOK_STATE),
    pasteBelowTable: loading ? null : pasteBelowTable(edits, o?.store, entry?.partName),
    refusal: edits.refusal,
    editDropped: edits.dropped,
    numberLocale: numberLocale,
    ...patch,
  };
}

/** Whether Undo and Redo are available: by the route's projection, else by the store. */
function historyState(
  o: Opened | null,
  edits: CellEditing
): Pick<EditorSnapshot, 'canUndo' | 'canRedo'> {
  const projected = o ? edits.route?.history?.(o.store) : undefined;
  if (projected) return { canUndo: projected.undo > 0, canRedo: projected.redo > 0 };
  return { canUndo: o?.store.canUndo ?? false, canRedo: o?.store.canRedo ?? false };
}
