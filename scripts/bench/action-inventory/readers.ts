// The reader registry: the queries of workbook and editor state whose callers the inventory
// lists. Start with the reads that the action performance design names (the worksheet index,
// worksheet facts, style lists, touched-part checks, array ranges, blocked and master cells,
// sorted keys) and the command state of the chrome. A new read joins this list in the change
// that adds it. A `.member` target matches a method call by name, without types: the sites
// that it finds carry the resolution `member-name`.

import type { ReaderSpec } from './types.ts';

const STORE = 'packages/core/src/store';
const EDITOR = 'packages/core/src/editor';

export const DEFAULT_READERS: readonly ReaderSpec[] = [
  {
    id: 'store.sheetIndex',
    target: `${STORE}/workbook/sheet-index.ts#sheetIndex`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.workbookIndex',
    target: `${STORE}/workbook/workbook-index.ts#workbookIndex`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.styleLists',
    target: `${STORE}/workbook/workbook-index.ts#styleLists`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.sharedStringItems',
    target: `${STORE}/workbook/workbook-index.ts#sharedStringItems`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.touchedPartViolation',
    target: `${STORE}/store/part-checks.ts#touchedPartViolation`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.arrayRangesOf',
    target: `${STORE}/store/cells.ts#arrayRangesOf`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.blockedCells',
    target: `${STORE}/store/clear-range.ts#blockedCells`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.masterCells',
    target: `${STORE}/store/clear-range.ts#masterCells`,
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'layout.sortedKeys',
    target: 'packages/core/src/layout/sheet-layout.ts#sortedKeys',
    owner: 'layout',
    kind: 'read',
  },
  {
    id: 'editor.sheetFacts',
    target: `${EDITOR}/sheet-facts.ts#sheetFacts`,
    owner: 'editor',
    kind: 'read',
  },
  {
    id: 'editor.hiddenLines',
    target: `${EDITOR}/sheet-facts.ts#hiddenLines`,
    owner: 'editor',
    kind: 'read',
  },
  {
    id: 'editor.toolbarCommandState',
    target: `${EDITOR}/toolbar-commands.ts#toolbarCommandState`,
    owner: 'editor',
    kind: 'read',
  },
  {
    id: 'editor.toolbarCommandStates',
    target: `${EDITOR}/toolbar-commands.ts#toolbarCommandStates`,
    owner: 'editor',
    kind: 'read',
  },
  { id: 'editor.subscribe', target: '.subscribe', owner: 'editor', kind: 'subscription' },
  { id: 'editor.on', target: '.on', owner: 'editor', kind: 'subscription' },
  {
    id: 'adapter.addEventListener',
    target: '.addEventListener',
    owner: 'adapter',
    kind: 'subscription',
  },
];
