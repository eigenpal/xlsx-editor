// The fixed sites come from the connected editor diff. A changed identity needs review.
const sheet = 'store.sheetIndex';

export const SITES = {
  announce: ['editor/cell-announcement', 'cellAnnouncement', sheet],
  begin: ['editor/cell-editing', 'CellEditing.begin', sheet],
  held: ['editor/held-entry', 'heldEntry', sheet],
  listen: ['editor/connected-editor', 'ConnectedSession.constructor', 'editor.subscribe'],
  text: ['editor/connected-display', 'connectedText', sheet],
  input: ['editor/connected-values', 'confirmedInput', sheet],
  proof: ['editor/connected-values', 'coversFormulas', sheet],
  step: ['editor/decimal-selection', 'decimalStepOps', sheet],
  number: ['editor/decimal-selection', 'numberAt', sheet],
  selection: ['editor/decimal-selection', 'selectionDecimalSteps', sheet],
  conditional: ['editor/editor-model', 'conditionalFormatAt', sheet],
  preview: ['editor/number-format-entry', 'previewNumberFormat', sheet],
  styles: ['editor/number-format-entry', 'previewNumberFormat', 'store.styleLists'],
  stale: ['editor/workbook-state', 'connectedStale', sheet],
  height: ['layout/row-results', 'geometryWithResults', 'store.sharedStringItems'],
} as const;

export type Site = keyof typeof SITES;
export const sites = Object.keys(SITES) as Site[];
export const states = (site: Site) =>
  site === 'listen'
    ? (['active', 'inactive', 'reopened', 'disposed'] as const)
    : (['active'] as const);
export type State = ReturnType<typeof states>[number];

export function siteId(site: Site) {
  const [file, name, reader] = SITES[site];
  return 'consumer:packages/core/src/' + file + '.ts#' + name + ':' + reader + ':1';
}
