// The part of the snapshot that the whole workbook gives: its kind, whether it is
// macro-enabled, its protection, the refusal of a rename or a delete of any sheet, the parts past
// a limit, and the theme colors. `editor-model.ts` builds the rest of the snapshot. A connected
// session adds the stale state of an input that waits for its receipt (`connectedStale`).

import {
  contentTypeOf,
  readWorkbookProtection,
  sheetIndex,
  xmlPartOf,
  type SheetEntry,
  type WorkbookIndex,
  type XlsxPackage,
} from '../store/index.ts';
import { sheetMayHoldFormula } from '../store/store/calc.ts';
import type { CellEditing } from './cell-editing.ts';
import { isMacroEnabledType, isTemplateType } from '../store/package/main-part-type.ts';
import { workbookTheme } from '../cascade/index.ts';
import { fileSheetRefusal } from './editor-sheets.ts';
import { partsPastLimit } from './parts-past-limit.ts';
import type { EditorSnapshot, WorkbookKind } from './editor-model.ts';

/** The part of a snapshot that the whole workbook gives. */
export type WorkbookState = Pick<
  EditorSnapshot,
  | 'workbookKind'
  | 'macroEnabled'
  | 'workbookProtection'
  | 'sheetEditRefusal'
  | 'partsPastLimit'
  | 'themeColors'
>;

/** The workbook state with no workbook open. */
export const NO_WORKBOOK_STATE: WorkbookState = Object.freeze({
  workbookKind: null,
  macroEnabled: false,
  workbookProtection: null,
  sheetEditRefusal: null,
  partsPastLimit: [],
  themeColors: [],
});

/**
 * The snapshot state of the workbook: its kind, its protection, and the refusal of a rename or
 * a delete of each sheet of the opened file (`fileSheetRefusal`), read once for each package.
 */
export function workbookState(pkg: XlsxPackage, index: WorkbookIndex): WorkbookState {
  const refusal = fileSheetRefusal(pkg, index);
  return {
    workbookKind: workbookKindOf(pkg, index),
    macroEnabled: isMacroEnabledType(contentTypeOf(pkg, index.mainPart)),
    workbookProtection: readWorkbookProtection(pkg, index),
    sheetEditRefusal: refusal,
    partsPastLimit: partsPastLimit(pkg),
    // The theme part is cached by its root, so the list keeps its identity.
    themeColors: workbookTheme(pkg, index).palette,
  };
}

/** The kind of a package's main part. A macro-enabled template is a template. */
export function workbookKindOf(pkg: XlsxPackage, index: WorkbookIndex): WorkbookKind {
  return isTemplateType(contentTypeOf(pkg, index.mainPart)) ? 'template' : 'workbook';
}

/**
 * The snapshot's `stale` while a connected session (`connected-editor.ts`) has an input that
 * waits for its receipt: true when the shown sheet holds a formula cell, as the stale notice
 * counts them (`sheetState`). The store has no stale flag for that input yet, and the shown
 * formula values can already be out of date. An omitted flag keeps the sheet's own state.
 */
export function connectedStale(
  edits: CellEditing,
  pkg: XlsxPackage | undefined,
  entry: SheetEntry | undefined
): { readonly stale: boolean } | null {
  const route = edits.route;
  if (!route || !pkg || !entry) return null;
  const waiting = route.waiting();
  if (!waiting && route.useStoredValues()) return null;
  const part = xmlPartOf(pkg, entry.partName);
  const holds = part !== undefined && (sheetIndex(part).formulas > 0 || sheetMayHoldFormula(part));
  // An empty sheet can have a complete result page. Only a sheet with formulas
  // has a connected calculation state to announce, even when all are current.
  if (!holds) return null;
  const result = !waiting && route.results();
  return { stale: !(result && result.complete && entry.name === result.sheet) };
}
