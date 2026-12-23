// The readers that keep hidden rows and columns out of a command. A changed identity needs review.
const sheet = ['store', 'sheetIndex'] as const;
const lines = ['editor', 'hiddenLines'] as const;
const arrays = ['store', 'arrayRangesOf'] as const;
const styles = ['store', 'styleLists'] as const;
const workbook = ['store', 'workbookIndex'] as const;

export const SITES = {
  pasteBefore: ['clipboard', 'WorkbookClipboard.#pasteInternal', sheet, 1],
  pasteAfter: ['clipboard', 'WorkbookClipboard.#pasteInternal', sheet, 2],
  place: ['clipboard', 'WorkbookClipboard.#place', sheet, 1],
  cellsIn: ['clipboard', 'cellsIn', sheet, 1],
  decimal: ['decimal-selection', 'editorDecimalStep', sheet, 1],
  entry: ['hidden-refusals', 'entryRefusal', sheet, 1],
  merge: ['hidden-refusals', 'hiddenMergeRefusal', sheet, 1],
  structure: ['hidden-refusals', 'structureSelectionRefusal', sheet, 1],
  clear: ['selection-ranges', 'selectionClearOps', sheet, 1],
  format: ['selection-ranges', 'selectionFormatOps', sheet, 1],
  check: ['selection-ranges', 'shownCheck', sheet, 1],
  clearState: ['selection-ranges', 'shownClearRefusals', sheet, 1],
  formatState: ['selection-ranges', 'shownFormatRefusal', sheet, 1],
  shownIn: ['selection-ranges', 'shownIn', sheet, 1],
  cellShown: ['shown-cells', 'cellShown', lines, 1],
  clearMany: ['shown-cells', 'clearManyOps', sheet, 1],
  clearRanges: ['shown-cells', 'clearRangesOps', sheet, 1],
  hiddenValue: ['shown-cells', 'hiddenValueIn', lines, 1],
  placeIndex: ['shown-cells', 'shownPlace', sheet, 1],
  placeLines: ['shown-cells', 'shownPlace', lines, 1],
  shownOf: ['shown-cells', 'shownOf', lines, 1],
  shownPart: ['shown-cells', 'shownPart', lines, 1],
  shownRuns: ['shown-cells', 'shownRuns', lines, 1],
  forFormat: ['selection-ranges', 'shownForFormat', sheet, 1],
  anyShown: ['shown-cells', 'anyShown', lines, 1],
  arrayMasters: ['../store/store/cells', 'arrayFormulaWhere', arrays, 1],
  arrayCells: ['../store/store/cells', 'arrayFormulaWhere', sheet, 1],
  wrapped: ['../store/store/clear-range', 'wrappedValueCell', sheet, 1],
  lockStyles: ['../store/store/sheet-protection', 'sheetLocks', styles, 1],
  lockIndex: ['../store/store/sheet-protection', 'sheetLocks', workbook, 1],
} as const;

export type Site = keyof typeof SITES;
export const sites = Object.keys(SITES) as Site[];

export function siteOf(site: Site) {
  const [file, name, [owner, reader], occurrence] = SITES[site];
  const path = file.startsWith('../') ? file.slice(3) : `editor/${file}`;
  const at = `packages/core/src/${path}.ts#${name}`;
  return {
    id: `consumer:${at}:${owner}.${reader}:${occurrence}`,
    site: at,
    owner,
    reader: `${owner}.${reader}`,
  };
}
