// The inventory subjects of the commands that act while a formula edit is open, written out by
// hand: the reads that a toolbar slot reaches through `runSlot`, `focus` of the editor instance,
// Undo and Redo of the Edit menu, and the double-click and the right press on a sheet tab in each
// adapter.
//
// A subject that the inventory drops, or holds as another kind or with other adapters or states,
// is drift: it gets an error and no record until this list and its checks change.

import type { Inventory } from '../../action-inventory/index.ts';
import {
  HOSTS,
  subjectDrift,
  type Host,
  type Runtime,
  type SubmenuSubject,
} from '../submenu/subjects.ts';

/** The runtimes that run checks. The core runs in a child process too, for its source faults. */
export const RUNTIMES: readonly Runtime[] = ['core', ...HOSTS];

/** A read that `runSlot` reaches: the list state (`pickKeeps`) or the styles (`slotPatch`). */
const slotRead = (key: string, reader: string): SubmenuSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:packages/core/src/editor/toolbar-commands.ts#runSlot:${reader}:1`,
  runtime: 'core',
  states: ['active'],
});

/** A row of the Edit menu. Both adapters share the route, so each gives its own records. */
const menuRow = (runtime: Host, key: 'undo' | 'redo'): SubmenuSubject => ({
  key,
  kind: 'route',
  id: `menu:CHROME_MENUS/edit:history.${key}`,
  runtime,
  states: ['editable', 'read-only'],
  adapters: HOSTS,
});

const TABS: Readonly<Record<Host, string>> = { react: 'SheetTabsPart', vue: 'SheetTabs' };

/** The subjects, in a fixed order. */
export const FORMULA_SUBJECTS: readonly SubmenuSubject[] = [
  slotRead('state', 'editor.toolbarCommandState'),
  slotRead('styles', 'store.styleLists'),
  {
    key: 'focus',
    kind: 'route',
    id: 'editor-api:XlsxEditorInstance#focus',
    runtime: 'core',
    states: ['editable'],
  },
  ...HOSTS.flatMap((host): SubmenuSubject[] => [
    menuRow(host, 'undo'),
    menuRow(host, 'redo'),
    {
      key: 'tab',
      kind: 'route',
      id: `pointer:${host}/${TABS[host]}:dblclick@button>inline`,
      runtime: host,
      states: ['editable', 'read-only'],
    },
    {
      key: 'tab-menu',
      kind: 'route',
      id: `pointer:${host}/${TABS[host]}:contextmenu@button>inline`,
      runtime: host,
      states: ['editable', 'read-only'],
    },
  ]),
];

export const subjectOf = (runtime: Runtime, key: string): SubmenuSubject | undefined =>
  FORMULA_SUBJECTS.find((s) => s.runtime === runtime && s.key === key);

export const formulaDrift = (head: Inventory) =>
  subjectDrift(head, FORMULA_SUBJECTS, 'formula-commands');
