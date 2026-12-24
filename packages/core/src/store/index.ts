// The `store` lane: package read and save, the canonical tree, the document store, and its ops.
// DOM-free.

export * from './cell-ref.ts';
export * from './limits.ts';
export * from './package/namespaces.ts';
export * from './package/tree.ts';
export * from './package/query.ts';
export * from './package-write/serialize.ts';
export * from './package-write/write.ts';
export * from './package/package.ts';
// The `limits` parameter type of `readXlsx`, as DOCX Editor's core `store` entry exports it.
export type { ZipLimits } from '@eigenpal/ooxml-core';
// The `limits` parameter type and the rejection type of `parseXmlPart`, for the same reason.
export type { XmlLimits, XmlRejection } from '@eigenpal/ooxml-core';
export * from './workbook/workbook-index.ts';
// Not `sheetIndexTestRecorder`: a work counter for tests stays off the entry.
export { cellKey, indexedCellRows, keyAddress, sheetIndex } from './workbook/sheet-index.ts';
export type { CellEntry, SheetIndex, SheetProblem } from './workbook/sheet-index.ts';
export * from './workbook/inherited-format.ts';
export * from './workbook/xstring.ts';
export {
  MAX_FORMULA_DEPTH,
  MAX_FORMULA_LENGTH,
  MAX_FORMULA_TOKENS,
  sheetNameNeedsQuotes,
  tokenizeFormula,
} from './formula/tokenizer.ts';
export type {
  FormulaProblem,
  FormulaToken,
  PlainTokenKind,
  RefAxis,
  RefEnd,
  ReferenceToken,
  SheetPrefix,
  TokenizeResult,
} from './formula/tokenizer.ts';
export * from './formula/format.ts';
export * from './formula/grammar.ts';
export { sharedFormulaText } from './store/shared-formulas.ts';
export {
  arrayFormulaIn,
  arrayRangeCount,
  cellChildBlocker,
  holdsWrappedValue,
  isIsoDate,
} from './store/cells.ts';
// Internal to the engine lanes: these take and give tree types (`XmlPart`, `Element`).
export { sheetMayHoldFormula } from './store/calc.ts';
export {
  cellHasFormula,
  cellMayHoldFormula,
  wrappedFormula,
  wrappedFormulas,
  wrappedValue,
} from './workbook/cell-formula.ts';
// Whether the order of the shared string items is proven, so an index names one item.
export { sharedStringOrder, type SharedStringOrder } from './workbook/shared-string-order.ts';
// The Table Definition part type tests, for a read-only reader of table names on the server.
export { TABLE_REL, tableContentTypeTest } from './workbook/table-types.ts';
// The tables and the reference items that a formula binder reads. Both are read-only.
export {
  referenceTables,
  type ReferenceTable,
  type TableSpan,
} from './workbook/table-references.ts';
export type { TableRange } from './workbook/table-types.ts';
export { structuredItems, type SpecItem } from './table-edit/structured-spec.ts';
export type {
  TableOp,
  TableRejectionCode,
  TableSelector,
  TableSortKey,
} from './table-edit/table-op-types.ts';
export type { WorksheetFilterOp, WorksheetSortKey } from './table-edit/worksheet-filter-ops.ts';
export type {
  HiddenWorksheetRow,
  WorksheetFilterItemsRequest,
  WorksheetRowVisibility,
} from './table-edit/worksheet-filter.ts';
export type {
  FilterPage,
  FilterRead,
  HiddenRowReason,
  HiddenTableRow,
  TableFilterItem,
  TableFilterItems,
  TableFilterItemsRequest,
  TableRowVisibility,
} from './table-edit/filter.ts';
export { STRUCTURE_SUBJECT_KINDS } from './store/ops.ts';
export type {
  CellInput,
  HistoryOp,
  InverseOp,
  OpRejection,
  StructureSubject,
  StructureSubjectKind,
  StructuralOpName,
  WorkbookOp,
} from './store/ops.ts';
export * from './store/format-patch.ts';
export {
  MAX_FORMAT_NEW_CELLS,
  clearFormatsOverflow,
  formatRangeOverflow,
} from './store/format-range.ts';
export {
  clearBlocker,
  clearRangeBlocker,
  rangeBounds,
  wrappedValueCell,
  type RangeBox,
} from './store/clear-range.ts';
export { firstValueLost, mergedRefMeeting, type CellOverride } from './store/merge-cells.ts';
export { MAX_STYLE_RECORDS } from './store/style-records.ts';
export { MAX_COLUMN_WIDTH, MAX_RESIZE_NEW_ROWS, MAX_ROW_HEIGHT } from './store/axis-size.ts';
export {
  STRUCTURE_PERMIT,
  cellLocked,
  lockedCellIn,
  protectionRefusal,
  readSheetProtection,
  readWorkbookProtection,
  type SheetProtection,
  type WorkbookProtection,
} from './store/sheet-protection.ts';
export * from './store/document-store.ts';
// The internal cached results write of a save-copy store (server task 2.4). Not a `WorkbookOp`.
export {
  CACHED_RESULTS_OP,
  cachedResultsWrite,
  type CachedCell,
  type CachedError,
  type CachedFormulaType,
  type CachedResult,
  type CachedResults,
  type CachedResultsWrite,
  type CachedSheet,
} from './store/cached-results.ts';
export { structureBlocker } from './structure/structure.ts';
export { workbookPartBlocker } from './structure/blockers.ts';
export { sheetPrefixText } from './structure/sheet-refs.ts';
export * from './package-write/save.ts';
export * from './workbook/hyperlinks.ts';
export {
  COMPOUND_SCAN_BYTES,
  WORKBOOK_FILE_FEATURES,
  inspectWorkbookFile,
  inspectWorkbookPackage,
  type WorkbookFeatureHandling,
  type WorkbookFileFeature,
  type WorkbookFileFeatureCount,
  type WorkbookFileInspection,
  type WorkbookFileInventory,
  type WorkbookFileRefusal,
  type WorkbookFileRefusalCode,
  type WorkbookFileVariant,
} from './file/file-inventory.ts';
export {
  MAX_TEMPLATE_RESETS,
  blankWorkbook,
  workbookFromTemplate,
  type NewWorkbookRefusal,
  type NewWorkbookResult,
  type TemplateReset,
} from './file/new-workbook.ts';
export {
  MAX_RECOVERY_COPIES,
  MAX_WAITING_SAVES,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  type AutosavePolicy,
  type DestinationWrite,
  type RecoveryCopy,
  type RecoveryPolicy,
  type RecoveryReason,
  type RecoveryStore,
  type WorkbookDestination,
  type WorkbookSaveRefusalCode,
  type WorkbookSaveOptions,
  type WorkbookSaveResult,
  type WorkbookSaveSession,
  type WorkbookSaveSessionOptions,
  type WorkbookSaveSource,
  type WorkbookSaveState,
  type WorkbookSaveWork,
  type WorkbookSourceRefusal,
} from './file/save-session.ts';
export type { WorkbookByteCapture, WorkbookSourceBytes } from './file/source-bytes.ts';
// The report preview of pivot tables: stored output only, never a refresh. Not
// `pivotWorkTestRecorder`: a work counter for tests stays off the entry.
export {
  pivotOutputOwner,
  pivotTablePreview,
  type PivotCacheEntry,
  type PivotLocation,
  type PivotOutputState,
  type PivotReportFields,
  type PivotReportProblem,
  type PivotReportProblemCode,
  type PivotStaleReason,
  type PivotTablePreview,
  type PivotTablePreviewOptions,
  type PivotTableReport,
  type PivotWorkbookProblem,
} from './pivot/pivot-preview.ts';
export type {
  PivotCacheDefinition,
  PivotCacheField,
  PivotCacheSource,
  PivotItem,
  PivotRecordsState,
  PivotSourceAvailability,
  PivotUnreadContent,
} from './pivot/pivot-cache.ts';
export type { PivotPartFailure } from './pivot/pivot-parts.ts';
export {
  DEFAULT_PIVOT_RECORD_LIMITS,
  readPivotCacheRecords,
  type PivotRecordLimits,
  type PivotRecordsRefusal,
  type PivotRecordsResult,
} from './pivot/pivot-records.ts';
