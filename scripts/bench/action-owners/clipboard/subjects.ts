// The inventory subjects of the grid clipboard and press changes, written out by hand: the
// `copy`, `cut` and `paste` listeners of the grid (`clipboardHandlers`, `clipboard-events.ts`),
// which now note the browser's own write and end a waiting copy or cut of cells when the cell
// editor's text is copied or cut; the press listener of the same handlers; the grid context menu,
// whose request now waits for the listeners of the press (`grid-context-menu.ts`); `attach`,
// which gives the surface its current stage; and `setMode`, which counts a change of mode for the
// delayed commands (`delayed-command.ts`).
//
// A subject that the inventory drops, or holds as another kind or with other adapters or states,
// is drift: it gets an error and no record until this list and its checks change.

import type { Adapter, Inventory, SubjectState } from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
/** The short name of a subject, used in check IDs and errors. Never a path. */
export type SubjectKey = 'copy' | 'cut' | 'paste' | 'press' | 'contextmenu' | 'attach' | 'setMode';

export interface ClipboardSubject {
  readonly key: SubjectKey;
  readonly id: string;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const PAGE: readonly Adapter[] = ['react', 'vue'];
const EDIT: readonly SubjectState[] = ['editable', 'read-only'];
const CORE: readonly Adapter[] = ['core'];

const page = (key: SubjectKey, id: string): ClipboardSubject => ({
  key,
  id,
  adapters: PAGE,
  states: EDIT,
});
const core = (key: SubjectKey, id: string): ClipboardSubject => ({
  key,
  id,
  adapters: CORE,
  states: ['editable'],
});

/** The subjects, in a fixed order. */
export const CLIPBOARD_SUBJECTS: readonly ClipboardSubject[] = [
  page('copy', 'clipboard:core/bindSurface:copy@els.scroller>clipboardHandlers().onCopy'),
  page('cut', 'clipboard:core/bindSurface:cut@els.scroller>clipboardHandlers().onCut'),
  page('paste', 'clipboard:core/bindSurface:paste@els.scroller>clipboardHandlers().onPaste'),
  page('press', 'pointer:core/bindSurface:pointerdown@els.scroller>clipboardHandlers().onPress'),
  page('contextmenu', 'pointer:core/bindGridContextMenu:contextmenu@els.stage>inline'),
  core('attach', 'editor-api:XlsxEditorInstance#attach'),
  core('setMode', 'editor-api:XlsxEditorInstance#setMode'),
];

export const SUBJECT_BY_KEY: ReadonlyMap<SubjectKey, ClipboardSubject> = new Map(
  CLIPBOARD_SUBJECTS.map((s) => [s.key, s])
);

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; keys: Set<SubjectKey> } {
  const errors: string[] = [];
  const keys = new Set<SubjectKey>();
  for (const s of CLIPBOARD_SUBJECTS) {
    const found = head.routes.find((r) => r.id === s.id);
    const code = !found
      ? 'missing subject'
      : !same(found.adapters, s.adapters) || !same(found.states, s.states)
        ? 'changed adapters or states'
        : null;
    if (!code) continue;
    errors.push(`clipboard: ${code} ${s.key}`);
    keys.add(s.key);
  }
  return { errors, keys };
}
