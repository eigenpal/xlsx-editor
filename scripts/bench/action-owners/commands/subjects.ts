// The inventory subjects that the command fixes changed, and that the `commands` checks execute,
// written out by hand. The command fixes run each editor command inside one command boundary
// (`packages/core/src/editor/command-boundary.ts`), and stamp a delayed command with the state of
// its press (`delayed-command.ts`). Two groups:
//
// - The sites (`SITES`): a read of `editor.toolbarCommandState` or `store.styleLists` that a
//   React or Vue site reaches through `runToolbarCommand` (`toolbar-commands.ts`): `pickKeeps`
//   reads the command state of the number format list, and `slotPatch` reads the number formats
//   that the workbook defines. Two kinds of site call it: the save key of the menu bar and of the
//   toolbar (`listenSaveKey`), which runs `file.save`, and `execute` of `useEditorCommand`. The
//   React `XlsxEditorMenu` and `XlsxEditorToolbar` are the same functions as their roots
//   (`Object.assign`), so the same cases run them.
// - The routes and core sites (`ROUTES`): the save of the instance, a DOM event of the grid
//   surface and of the cell editor, the toolbar command in core, the store change of the editor,
//   the clipboard routes and the other slots of the menu bar, the context menu and the toolbar,
//   the grid keys, and the destroy of the editor, through the instance in core and through each adapter root.
//
// The run compares each entry with the head inventory (`index.ts`): a subject that moved, lost
// an adapter or state, or gained one, gives an error, so a change to the source cannot pass on
// an old list.

import type { Adapter, SubjectKind, SubjectState } from '../../action-inventory/index.ts';

export type PageAdapter = 'react' | 'vue';
/** The site that a case mounts: the menu bar, the toolbar, or a control with the hook. */
export type CommandSite = 'menu' | 'toolbar' | 'hook';
/** The reader of a subject: the command state, or the number formats of the workbook. */
export type CommandReader = 'state' | 'styles';

export interface CommandSubject {
  readonly kind: SubjectKind;
  readonly id: string;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

/** A subject of `SITES`: a read of one reader at one site. */
interface SiteSubject extends CommandSubject {
  readonly site: CommandSite;
  readonly reader: CommandReader;
}

/** A read of an adapter: it runs while the site is in use (`active`) and while it is not. */
const STATES: readonly SubjectState[] = ['active', 'inactive'];
const READER_IDS: Readonly<Record<CommandReader, string>> = {
  state: 'editor.toolbarCommandState',
  styles: 'store.styleLists',
};

const CORE: readonly Adapter[] = ['core'];
const BOTH: readonly Adapter[] = ['react', 'vue'];
const EDIT: readonly SubjectState[] = ['editable', 'read-only'];
const LIFE: readonly SubjectState[] = ['active', 'disposed'];
const CONSUMER: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];
const route = (id: string, adapters: readonly Adapter[], states: readonly SubjectState[]) =>
  ({ kind: 'route', id, adapters, states }) as const;
/** A slot of a menu of the menu bar (`CHROME_MENUS`), in both adapters and both modes. */
const menu = (id: string, slot: string) => route(`menu:CHROME_MENUS/${id}:${slot}`, BOTH, EDIT);
/** A slot in a toolbar, in both adapters and both modes. */
const toolbarRoute = (slot: string) => route(`toolbar:${slot}`, BOTH, EDIT);
/** A named key of the key table of the grid, in both adapters and both modes. */
const gridKey = (binding: string) => route(`key:core/handleGridKey:${binding}`, BOTH, EDIT);
const coreConsumer = (path: string, states: readonly SubjectState[]) =>
  ({
    kind: 'consumer',
    id: `consumer:packages/core/src/editor/${path}`,
    adapters: CORE,
    states,
  }) as const;
/** A site of the key table that names no key or call. A dynamic site needs one live probe. */
const gridKeySite = (ordinal: number) =>
  ({
    kind: 'dynamic',
    id: `dynamic:packages/core/src/editor/grid-keys.ts#handleGridKey:unresolved-key-binding:${ordinal}`,
    adapters: BOTH,
    states: ['active'],
  }) as const satisfies CommandSubject;
const toolbar = (symbol: string, reader: string) =>
  coreConsumer(`toolbar-commands.ts#${symbol}:${reader}:1`, ['active']);

function site(
  adapter: PageAdapter,
  file: string,
  symbol: string,
  where: CommandSite,
  reader: CommandReader,
  ordinal: number
): SiteSubject {
  return {
    kind: 'consumer',
    id: `consumer:packages/${adapter}/src/${file}#${symbol}:${READER_IDS[reader]}:${ordinal}`,
    adapters: [adapter],
    states: STATES,
    site: where,
    reader,
  };
}

const R_MENU = 'menu/Menu.tsx';
const R_TOOLBAR = 'toolbar/Toolbar.tsx';
const HOOK = 'useEditorCommand.ts';

const SITES = {
  reactMenuState: site('react', R_MENU, 'XlsxEditorMenu', 'menu', 'state', 1),
  reactMenuStyles: site('react', R_MENU, 'XlsxEditorMenu', 'menu', 'styles', 1),
  reactMenuRootState: site('react', R_MENU, 'XlsxEditorMenuRoot', 'menu', 'state', 1),
  reactMenuRootStyles: site('react', R_MENU, 'XlsxEditorMenuRoot', 'menu', 'styles', 1),
  reactToolbarState: site('react', R_TOOLBAR, 'XlsxEditorToolbar', 'toolbar', 'state', 1),
  reactToolbarStyles: site('react', R_TOOLBAR, 'XlsxEditorToolbar', 'toolbar', 'styles', 1),
  reactToolbarRootState: site('react', R_TOOLBAR, 'XlsxEditorToolbarRoot', 'toolbar', 'state', 1),
  reactToolbarRootStyles: site('react', R_TOOLBAR, 'XlsxEditorToolbarRoot', 'toolbar', 'styles', 1),
  // The hook's first state read is its selector (`editorCommandSlice`); the second is the
  // command's, through `runToolbarCommand`.
  reactHookState: site('react', HOOK, 'useEditorCommand', 'hook', 'state', 2),
  reactHookStyles: site('react', HOOK, 'useEditorCommand', 'hook', 'styles', 1),
  vueMenuRootState: site('vue', R_MENU, 'XlsxEditorMenuRoot', 'menu', 'state', 1),
  vueMenuRootStyles: site('vue', R_MENU, 'XlsxEditorMenuRoot', 'menu', 'styles', 1),
  vueToolbarRootState: site('vue', R_TOOLBAR, 'XlsxEditorToolbarRoot', 'toolbar', 'state', 1),
  vueToolbarRootStyles: site('vue', R_TOOLBAR, 'XlsxEditorToolbarRoot', 'toolbar', 'styles', 1),
  vueHookState: site('vue', HOOK, 'useEditorCommand', 'hook', 'state', 2),
  vueHookStyles: site('vue', HOOK, 'useEditorCommand', 'hook', 'styles', 1),
} as const satisfies Record<string, SiteSubject>;

const ROUTES = {
  // The save of the instance: a listener hears the save once, after its commit.
  apiSave: route('editor-api:XlsxEditorInstance#save', CORE, ['editable']),
  apiSaveInTasks: route('editor-api:XlsxEditorInstance#saveInTasks', CORE, ['editable']),
  // The members of the instance that a refused entry and a hidden row or column changed.
  apiDismissRefusal: route('editor-api:XlsxEditorInstance#dismissRefusal', CORE, ['editable']),
  apiSelectAll: route('editor-api:XlsxEditorInstance#selectAll', CORE, ['editable']),
  apiSelectRanges: route('editor-api:XlsxEditorInstance#selectRanges', CORE, ['editable']),
  // A DOM event of the grid surface: one event, one command.
  gridListener: coreConsumer('grid-surface.ts#listener:adapter.addEventListener:1', CONSUMER),
  gridDynamic: {
    kind: 'dynamic',
    id: 'dynamic:packages/core/src/editor/grid-surface.ts#listener:unresolved-event-binding:1',
    adapters: BOTH,
    // A dynamic site needs one live probe (`subjectsOf`).
    states: ['active'],
  },
  // The grid keys (`key-cases.ts`): End and Mod+Home, and the two sites of the key table whose
  // key or call the inventory cannot name: the last move of the table (such as an arrow or Home),
  // and the reads of the editor through the host of the table (such as the last cell of Mod+End).
  gridEnd: route('key:core/handleGridKey:End>goTo(_,_,_)', BOTH, EDIT),
  gridStart: route('key:core/handleGridKey:Mod+Home>goToStart(_,_)', BOTH, EDIT),
  // Enter and Tab (`move-cases.ts`): the next cell of a selection, the step to another cell, the
  // column of a Tab run, and the Tab that leaves the grid.
  gridEnterNext: gridKey('Enter?next>host.setSelection(_,_,_)'),
  gridTabNext: gridKey('Tab?next>host.setSelection(_,_,_)'),
  gridEnterSelect: gridKey('Enter>host.select(_)'),
  gridTabSelect: gridKey('Tab>host.select(_)'),
  gridEnterRun: gridKey('Enter>host.tabReturn.moved(_,_,_,_,_,_)'),
  gridTabRun: gridKey('Tab>host.tabReturn.moved(_,_,_,_,_,_)'),
  gridTabLeave: gridKey('Tab>host.tabReturn.end()'),
  gridKeyMove: gridKeySite(3),
  gridKeyHost: gridKeySite(4),
  // The cells with content that the grid keys read, in core.
  gridFacts: coreConsumer('xlsx-editor.ts#Editor.facts:editor.sheetFacts:1', ['active']),
  gridFactsIndex: coreConsumer('xlsx-editor.ts#Editor.facts:store.sheetIndex:1', ['active']),
  // The toolbar command in core, inside the boundary (`runToolbarCommand`) and in it.
  toolbarState: toolbar('runToolbarCommand', 'editor.toolbarCommandState'),
  toolbarStyles: toolbar('runToolbarCommand', 'store.styleLists'),
  toolbarNowState: toolbar('runToolbarCommandNow', 'editor.toolbarCommandState'),
  toolbarNowStyles: toolbar('runToolbarCommandNow', 'store.styleLists'),
  // The clipboard routes that the delayed command stamp changed (`delayed-command.ts`): the
  // paste lands only on the workbook, sheet, selection, cell edit and copied cells of the press.
  // The menu bar, the grid context menu and a toolbar slot run the same slots.
  pasteMenubar: route('menu:CHROME_MENUS/edit:edit.paste', BOTH, EDIT),
  pasteContext: route('menu:gridContextMenuEntries:edit.paste', BOTH, EDIT),
  pasteToolbar: route('toolbar:edit.paste', BOTH, EDIT),
  copyMenubar: route('menu:CHROME_MENUS/edit:edit.copy', BOTH, EDIT),
  copyContext: route('menu:gridContextMenuEntries:edit.copy', BOTH, EDIT),
  copyToolbar: route('toolbar:edit.copy', BOTH, EDIT),
  cutMenubar: route('menu:CHROME_MENUS/edit:edit.cut', BOTH, EDIT),
  cutContext: route('menu:gridContextMenuEntries:edit.cut', BOTH, EDIT),
  cutToolbar: route('toolbar:edit.cut', BOTH, EDIT),
  // The other slots that the command boundary changed: each press is one editor command.
  selectAllMenubar: menu('edit', 'edit.selectAll'),
  selectAllToolbar: toolbarRoute('edit.selectAll'),
  openMenubar: menu('file', 'file.open'),
  openToolbar: toolbarRoute('file.open'),
  mergeMenubar: menu('format', 'merge.merge'),
  mergeCenterMenubar: menu('format', 'merge.mergeCenter'),
  unmergeMenubar: menu('format', 'merge.unmerge'),
  mergeContext: route('menu:gridContextMenuEntries:merge.merge', BOTH, EDIT),
  unmergeContext: route('menu:gridContextMenuEntries:merge.unmerge', BOTH, EDIT),
  mergeToolbar: toolbarRoute('merge.merge'),
  mergeCenterToolbar: toolbarRoute('merge.mergeCenter'),
  unmergeToolbar: toolbarRoute('merge.unmerge'),
  sheetAddMenubar: menu('insert', 'sheet.add'),
  sheetAddToolbar: toolbarRoute('sheet.add'),
  headingsMenubar: menu('view', 'view.headings'),
  headingsToolbar: toolbarRoute('view.headings'),
  zoomInMenubar: menu('view', 'view.zoomIn'),
  zoomInToolbar: toolbarRoute('view.zoomIn'),
  zoomOutMenubar: menu('view', 'view.zoomOut'),
  zoomOutToolbar: toolbarRoute('view.zoomOut'),
  zoomResetMenubar: menu('view', 'view.zoomReset'),
  zoomResetToolbar: toolbarRoute('view.zoomReset'),
  // The cell editor sites that the delayed command stamp changed (`cell-editor.ts`): each
  // change counts, so a delayed command sees a composition or an edit and its undo.
  cellInputListener: coreConsumer(
    'cell-editor.ts#CellEditor.constructor:adapter.addEventListener:1',
    CONSUMER
  ),
  compositionStart: route(
    'composition:core/CellEditor.constructor:compositionstart@_>inline',
    BOTH,
    EDIT
  ),
  compositionEnd: route(
    'composition:core/CellEditor.constructor:compositionend@_>inline',
    BOTH,
    EDIT
  ),
  cellEditorClose: route('lifecycle:core/CellEditor:close>CellEditor.close', BOTH, LIFE),
  // The destroy of the editor: the listeners hear the commit of the open edit, or its refusal,
  // while the workbook is still open, then the snapshot is the empty one (`destroy-cases.ts`).
  apiDestroy: route('editor-api:XlsxEditorInstance#destroy', CORE, ['editable']),
  editorDestroy: route('lifecycle:core/Editor:destroy>Editor.destroy', BOTH, LIFE),
  // The store change of the editor: the load path names its store type through `Opened`.
  storeChange: coreConsumer('xlsx-editor.ts#Editor.onStoreChange:store.workbookIndex:1', [
    'active',
  ]),
} as const satisfies Record<string, CommandSubject>;

export const S = { ...SITES, ...ROUTES } as const;
export type SubjectKey = keyof typeof S;
export const COMMAND_SUBJECTS: readonly CommandSubject[] = Object.values(S);

/** True when a subject needs only the core runtime: its checks run on every invocation. */
export const isCore = (s: CommandSubject): boolean => s.adapters.every((a) => a === 'core');

/** The subjects that a case of `site` and `readers` runs in `adapter`. */
export function subjectsOf(
  adapter: PageAdapter,
  where: CommandSite,
  readers: readonly CommandReader[]
): SubjectKey[] {
  return (Object.keys(SITES) as (keyof typeof SITES)[]).filter((key) => {
    const s = SITES[key];
    return s.adapters.includes(adapter) && s.site === where && readers.includes(s.reader);
  });
}
