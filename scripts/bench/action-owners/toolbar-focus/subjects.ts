// The inventory subjects of the keyboard return of the toolbar, written out by hand: the press of
// each toolbar part and of each bar that gives the keyboard back to the grid, the press and the
// hover on a menu of the menu bar, the press, key and cleanup that close
// a toolbar popup, the cleanup of an open menu of the menu bar, the cleanup of a dialog, and the
// state of the format slot that the number format dialog reads. In core: the listeners of a press
// and of a focus move that close a popup, and `setEditText`, which keeps the field that typed.
//
// A subject that the inventory drops, or holds as another kind or with other adapters or states,
// is drift: it gets an error and no record until this list and its checks change.

import type { Inventory, SubjectState } from '../../action-inventory/index.ts';
import {
  HOSTS,
  subjectDrift,
  type Host,
  type Runtime,
  type SubmenuSubject,
} from '../submenu/subjects.ts';

const EDIT: readonly SubjectState[] = ['editable', 'read-only'];
const LIFETIME: readonly SubjectState[] = ['active', 'disposed'];

/**
 * The presses of the toolbar parts (`toolbar/parts.tsx`), of the root of each bar, and of a menu of
 * the menu bar, by the key of the subject. A hover also switches the open menu.
 */
const PRESSES = {
  button: 'ToolbarButton:click@props>inline',
  main: 'ColorPalette:click@button>apply(_)',
  swatch: 'ColorPalette:click@button.xlsx-toolbar-swatch>apply(_)',
  clear: 'ColorPalette:click@button.xlsx-toolbar-color-clear>apply(_)',
  hex: 'ColorPalette:click@button.xlsx-toolbar-color-apply>inline',
  list: 'ToolbarList:click@li>pick(_)',
  menu: 'MenuItem:click@button.xlsx-toolbar-row>inline',
  more: 'MoreFormatsItem:click@button.xlsx-toolbar-list-more>inline',
  opener: 'NumberFormatDialogButton:click@button>inline',
  moreButton: 'MorePanel:click@button.xlsx-toolbar-button>popup.toggle()',
  colorButton: 'ColorPalette:click@button.xlsx-toolbar-button>inline',
  menuButton: 'GroupMenu:click@button.xlsx-toolbar-button>inline',
  toolbarPress: 'XlsxEditorToolbarRoot:mousedown@div>guardBarMousedown(_,_)',
  menubarPress: 'XlsxEditorMenuRoot:mousedown@div>guardBarMousedown(_,_)',
  menubarButton: 'BarMenu:click@button.xlsx-menu-trigger>bar.open(_)',
  menubarHover: 'BarMenu:mouseenter@button.xlsx-menu-trigger>inline',
} as const;

/** The press of the button of a list, a component in one adapter and a function in the other. */
const LIST_BUTTON: Readonly<Record<Host, string>> = {
  react: 'Trigger:click@button>inline',
  vue: 'trigger:click@button>inline',
};

/** The cleanups: of a toolbar popup, of an open menu of the menu bar, and of a dialog. */
const CLEANUP: Readonly<Record<Host, Readonly<Record<'popup' | 'menubar' | 'frame', string>>>> = {
  react: {
    popup: 'useDropdownClose:useEffect@cleanup>inline',
    menubar: 'XlsxEditorMenuRoot:useEffect@cleanup>stops.forEach(_)',
    frame: 'DialogFrame:useLayoutEffect@cleanup>inline',
  },
  vue: {
    popup: 'useDropdownClose:onCleanup@watch>inline',
    menubar: 'XlsxEditorMenuRoot:onCleanup@watch>stops.forEach(_)',
    frame: 'DialogFrame:onBeforeUnmount@scope>inline',
  },
};

const route = (
  runtime: Host,
  key: string,
  id: string,
  states: readonly SubjectState[] = EDIT
): SubmenuSubject => ({ key, kind: 'route', id, runtime, states });

/** A listener of core that both adapters install: each host gives its own records. */
const shared = (runtime: Host, key: string, id: string): SubmenuSubject => ({
  ...route(runtime, key, id),
  adapters: HOSTS,
});

/** A read of the state of the `number.custom` slot by the dialog or its host. */
const slotRead = (runtime: Host, key: string, symbol: string, n: number): SubmenuSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:packages/${runtime}/src/toolbar/NumberFormatDialog.tsx#${symbol}:editor.toolbarCommandState:${n}`,
  runtime,
  states: ['active', 'inactive'],
});

const hostSubjects = (host: Host): SubmenuSubject[] => [
  ...Object.entries(PRESSES).map(([key, id]) => route(host, key, `pointer:${host}/${id}`)),
  route(host, 'listButton', `pointer:${host}/${LIST_BUTTON[host]}`),
  shared(
    host,
    'escape',
    'key:core/listenForPopupEscape:Escape>listenForPopupEscape.options.close(_)'
  ),
  shared(
    host,
    'outside',
    'pointer:core/listenForOutsidePress:pointerdown@doc?capture>onPointerDown'
  ),
  route(host, 'popup', `lifecycle:${host}/${CLEANUP[host].popup}`, LIFETIME),
  route(host, 'menubar', `lifecycle:${host}/${CLEANUP[host].menubar}`, LIFETIME),
  route(host, 'frame', `lifecycle:${host}/${CLEANUP[host].frame}`, LIFETIME),
  // The dialog stays open while its start holds, an Apply checks the start again, and an open
  // makes the start.
  slotRead(host, 'current', 'NumberFormatDialog', 1),
  slotRead(host, 'apply', 'NumberFormatDialog', 2),
  slotRead(host, 'start', 'NumberFormatDialogHost', 1),
];

/** The document listener of a popup, which a function of `popup-escape.ts` adds. */
const popupListener = (key: string, symbol: string): SubmenuSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:packages/core/src/editor/popup-escape.ts#${symbol}:adapter.addEventListener:1`,
  runtime: 'core',
  states: ['active', 'inactive', 'reopened', 'disposed'],
});

/** The subjects, in a fixed order. */
export const FOCUS_SUBJECTS: readonly SubmenuSubject[] = [
  ...HOSTS.flatMap(hostSubjects),
  popupListener('listener', 'listenForOutsidePress'),
  popupListener('focusLeave', 'listenForPopupFocusLeave'),
  {
    key: 'editText',
    kind: 'route',
    id: 'editor-api:XlsxEditorInstance#setEditText',
    runtime: 'core',
    states: ['editable'],
  },
];

export const subjectOf = (runtime: Runtime, key: string): SubmenuSubject | undefined =>
  FOCUS_SUBJECTS.find((s) => s.runtime === runtime && s.key === key);

export const focusDrift = (head: Inventory) => subjectDrift(head, FOCUS_SUBJECTS, 'toolbar-focus');
