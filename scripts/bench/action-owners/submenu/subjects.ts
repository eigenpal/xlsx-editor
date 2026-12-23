// The inventory subjects of the submenus of the menu bar, written out by hand: the hover, press
// and key handlers of a submenu row in each adapter host, the state of its rows that one adapter's
// row reads, the cleanup that stops the placement of a panel, and the two listeners of that
// placement in `placeMenuPanel` (`packages/core/src/editor/menu-placement.ts`).
//
// A subject that the inventory drops, or holds as another kind or with other adapters or states,
// is drift: it gets an error and no record until this list and its checks change.

import {
  subjectsOf,
  type Adapter,
  type Inventory,
  type SubjectKind,
  type SubjectState,
} from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export const HOSTS: readonly Host[] = ['react', 'vue'];
export type Runtime = Host | 'core';

export interface SubmenuSubject {
  /** The short name of the subject, used in check IDs and errors. Never a path. */
  readonly key: string;
  readonly kind: SubjectKind;
  readonly id: string;
  readonly runtime: Runtime;
  readonly states: readonly SubjectState[];
  /** The adapters of a subject that both hosts share. By default, the runtime alone. */
  readonly adapters?: readonly Adapter[];
}

const EDIT: readonly SubjectState[] = ['editable', 'read-only'];

const route = (
  runtime: Host,
  key: string,
  id: string,
  states: readonly SubjectState[] = EDIT
): SubmenuSubject => ({ key, kind: 'route', id, runtime, states });

const arrow = (runtime: Host, key: string, handler: string, n: number): SubmenuSubject => ({
  key,
  kind: 'dynamic',
  id: `dynamic:packages/${runtime}/src/menu/parts.tsx#XlsxEditorMenuSubmenu/${handler}:unresolved-key-binding:${n}`,
  runtime,
  states: ['active'],
});

const listener = (key: string, n: number): SubmenuSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:packages/core/src/editor/menu-placement.ts#placeMenuPanel:adapter.addEventListener:${n}`,
  runtime: 'core',
  states: ['active', 'inactive', 'reopened', 'disposed'],
});

const pointer = (host: Host): SubmenuSubject[] => [
  route(host, 'press', `pointer:${host}/XlsxEditorMenuSubmenu:click@button.xlsx-menu-row>inline`),
  route(host, 'enter', `pointer:${host}/XlsxEditorMenuSubmenu:pointerenter@div>inline`),
  route(host, 'leave', `pointer:${host}/XlsxEditorMenuSubmenu:pointerleave@div>inline`),
];

const REACT_KEY = 'key:react/XlsxEditorMenuSubmenu/onKeyDown:';
/** The separate call that moves the focus into a panel that shows already. */
const INTO = '?expr&open>focusMenuPanelEdge(_,lit#a7937b64b8ca)';
const VUE_KEY = 'key:vue/XlsxEditorMenuSubmenu/onKeydown:';

/**
 * The subjects, in a fixed order. In one adapter, a key that opens a panel (`*.show`) and a key
 * that enters a panel that hover opened (`*.into`) are two calls of one handler. In the other, one
 * call does both, so its subject takes the checks of both.
 */
export const SUBMENU_SUBJECTS: readonly SubmenuSubject[] = [
  ...pointer('react'),
  route('react', 'Enter.show', `${REACT_KEY}Enter>show(_)`),
  route('react', 'Enter.into', `${REACT_KEY}Enter${INTO}`),
  route('react', 'Space.show', `${REACT_KEY}Space>show(_)`),
  route('react', 'Space.into', `${REACT_KEY}Space${INTO}`),
  arrow('react', 'Arrow.into', 'onKeyDown', 1),
  arrow('react', 'Arrow.show', 'onKeyDown', 2),
  route(
    'react',
    'placement',
    'lifecycle:react/MenuPanel:useLayoutEffect@cleanup>returns:placeMenuPanel',
    ['active', 'disposed']
  ),
  ...pointer('vue'),
  route('vue', 'Enter.show', `${VUE_KEY}Enter>show(_)`),
  route('vue', 'Space.show', `${VUE_KEY}Space>show(_)`),
  arrow('vue', 'Arrow.show', 'onKeydown', 1),
  route('vue', 'placement', 'lifecycle:vue/MenuPanel:onCleanup@watch>returns:placeMenuPanel', [
    'active',
    'disposed',
  ]),
  {
    key: 'rows',
    kind: 'consumer',
    id: 'consumer:packages/vue/src/menu/parts.tsx#XlsxEditorMenuSubmenu:editor.toolbarCommandState:1',
    runtime: 'vue',
    states: ['active', 'inactive'],
  },
  listener('resize', 1),
  listener('scroll', 2),
];

/** The subject of `key` in `runtime`: one call can take the checks of two calls of the other. */
export function subjectOf(runtime: Runtime, key: string): SubmenuSubject | undefined {
  const own = runtime === 'vue' ? key.replace('.into', '.show') : key;
  return SUBMENU_SUBJECTS.find((s) => s.runtime === runtime && s.key === own);
}

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, or states. */
export function subjectDrift(
  head: Inventory,
  list: readonly SubmenuSubject[] = SUBMENU_SUBJECTS,
  name = 'submenu'
): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  const subjects = subjectsOf(head);
  for (const s of list) {
    const found = subjects.get(s.id);
    const adapters: readonly Adapter[] = s.adapters ?? [s.runtime];
    const code = !found
      ? 'missing subject'
      : found.kind !== s.kind || !same(found.adapters, adapters) || !same(found.states, s.states)
        ? 'changed kind, adapters or states'
        : null;
    if (!code) continue;
    errors.push(`${name}: ${code} ${s.runtime}.${s.key}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
