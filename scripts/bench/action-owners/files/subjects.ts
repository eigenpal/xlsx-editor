// The inventory subjects of the file session step that the `files` checks exercise, with the
// adapters and states that each one must verify. The list is fixed by hand: a subject that the
// inventory adds, drops, or gives other adapters or states is drift, and the checks refuse to
// give any record for it until this list and its checks change (`subjectDrift`).

import type { Adapter, Inventory, SubjectState } from '../../action-inventory/index.ts';

const SESSION = 'packages/core/src/editor/file-session.ts#createWorkbookFileSession';
const INVENTORY = 'packages/core/src/store/file/file-inventory.ts';
const NEW = 'packages/core/src/store/file/new-workbook.ts';

/** `editor.on('change')` of the session: it ends the binding when another caller loads. */
export const SESSION_ON_LOAD = `consumer:${SESSION}:editor.on:1`;
/** `editor.on('change')` inside an open: it counts the loads that settle during the open. */
export const SESSION_ON_OPEN = `consumer:${SESSION}:editor.on:2`;
/** `store.subscribe` of the save source of a binding. */
export const SESSION_STORE = `consumer:${SESSION}:editor.subscribe:1`;
/** `saves.subscribe(publish)` of a binding. */
export const SESSION_SAVES = `consumer:${SESSION}:editor.subscribe:2`;
/** The inventory of an opened package, through `inspectWorkbookPackage`. */
export const SESSION_INDEX = `consumer:${SESSION}:store.workbookIndex:1`;
// A typed event uses both sites. EditorListeners.on supplies the notification round,
// and onEditorEvent subscribes and compares snapshots.
const EVENTS = 'consumer:packages/core/src/editor/editor-events.ts#';
export const LISTENERS_ON = `${EVENTS}EditorListeners.on:editor.subscribe:1`;
export const EVENT_SUBSCRIBE = `${EVENTS}onEditorEvent:editor.subscribe:1`;
/** `store.subscribe` of the editor load. */
export const LOAD_STORE =
  'consumer:packages/core/src/editor/xlsx-editor.ts#Editor.loadBytes:editor.subscribe:1';
export const INSPECT_FILE = `consumer:${INVENTORY}#inspectWorkbookFile:store.workbookIndex:1`;
export const INSPECT_PACKAGE = `consumer:${INVENTORY}#inspectWorkbookPackage:store.workbookIndex:1`;
export const INVENTORY_OF = `consumer:${INVENTORY}#inventoryOf:store.workbookIndex:1`;
export const RESETS_SHEET = `consumer:${NEW}#formulaInResets:store.sheetIndex:1`;
export const RESETS_BOOK = `consumer:${NEW}#formulaInResets:store.workbookIndex:1`;
export const TEMPLATE_SHEET = `consumer:${NEW}#workbookFromTemplate:store.sheetIndex:1`;
export const TEMPLATE_BOOK = `consumer:${NEW}#workbookFromTemplate:store.workbookIndex:1`;
export const TEMPLATE_RESETS_BOOK = `consumer:${NEW}#workbookFromTemplate:store.workbookIndex:2`;
/** `source.subscribe` of a save session: it arms autosave on each content change. */
export const SAVE_SOURCE =
  'consumer:packages/core/src/store/file/save-session.ts#createWorkbookSaveSession:editor.subscribe:1';
/** The output check of a save: the bytes open in the editor again. */
export const OUTPUT_CHECK =
  'consumer:packages/core/src/store/file/openable-output.ts#checkOutput:store.workbookIndex:1';
/** The direct load of the editor, which reaches the changed `Editor.loadBytes`. */
export const EDITOR_LOAD = 'editor-api:XlsxEditorInstance#load';
export const SAVE_CLOSE = 'lifecycle:core/createWorkbookSaveSession:close@object>inline';
export const SESSION_CLOSE = 'lifecycle:core/createWorkbookFileSession:close@object>inline';
export const EDITOR_DESTROY = 'lifecycle:core/Editor:destroy>Editor.destroy';
export const REACT_ROOT_CLEANUP = 'lifecycle:react/XlsxEditorRoot:useEffect@cleanup>inline';

const LIFE: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];
const ROUTE: readonly SubjectState[] = ['active', 'disposed'];
const READ: readonly SubjectState[] = ['active'];

export interface FileSubject {
  readonly id: string;
  /** A constant label for errors: an error never names a path. */
  readonly label: string;
  readonly kind: 'route' | 'consumer';
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const consumer = (label: string, id: string, states: readonly SubjectState[]): FileSubject => ({
  id,
  label,
  kind: 'consumer',
  adapters: ['core'],
  states,
});
const route = (
  label: string,
  id: string,
  adapters: readonly Adapter[],
  states: readonly SubjectState[] = ROUTE
): FileSubject => ({
  id,
  label,
  kind: 'route',
  adapters,
  states,
});

/** The subjects, in a fixed order. */
export const FILE_SUBJECTS: readonly FileSubject[] = [
  consumer('session-on-load', SESSION_ON_LOAD, LIFE),
  consumer('session-on-open', SESSION_ON_OPEN, LIFE),
  consumer('session-store', SESSION_STORE, LIFE),
  consumer('session-saves', SESSION_SAVES, LIFE),
  consumer('session-index', SESSION_INDEX, READ),
  consumer('load-store', LOAD_STORE, LIFE),
  consumer('listeners-on', LISTENERS_ON, LIFE),
  consumer('event-subscribe', EVENT_SUBSCRIBE, LIFE),
  consumer('inspect-file', INSPECT_FILE, READ),
  consumer('inspect-package', INSPECT_PACKAGE, READ),
  consumer('inventory-of', INVENTORY_OF, READ),
  consumer('resets-sheet', RESETS_SHEET, READ),
  consumer('resets-book', RESETS_BOOK, READ),
  consumer('template-sheet', TEMPLATE_SHEET, READ),
  consumer('template-book', TEMPLATE_BOOK, READ),
  consumer('template-resets-book', TEMPLATE_RESETS_BOOK, READ),
  consumer('save-source', SAVE_SOURCE, LIFE),
  consumer('output-check', OUTPUT_CHECK, READ),
  route('editor-load', EDITOR_LOAD, ['core'], ['editable']),
  route('save-close', SAVE_CLOSE, ['core']),
  route('session-close', SESSION_CLOSE, ['react', 'vue']),
  route('react-root-cleanup', REACT_ROOT_CLEANUP, ['react']),
  route('editor-destroy', EDITOR_DESTROY, ['react', 'vue']),
];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().every((v, i) => v === [...b].sort()[i]);

/**
 * The fixed subjects that the inventory does not hold as listed: absent, of another kind, or
 * with other adapters or states. Each error is a constant code and the subject label.
 */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  for (const s of FILE_SUBJECTS) {
    const found =
      s.kind === 'route'
        ? head.routes.find((r) => r.id === s.id)
        : head.consumers.find((c) => c.id === s.id);
    const code = !found
      ? 'missing subject'
      : !same(found.adapters, s.adapters) || !same(found.states, s.states)
        ? 'changed adapters or states'
        : null;
    if (!code) continue;
    errors.push(`files: ${code} ${s.label}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
