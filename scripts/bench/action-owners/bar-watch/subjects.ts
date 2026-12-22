// The inventory subjects of the size watch of each bar: the effect or watch cleanup that stops
// `observeToolbar` or `observeMenuBar`, in each adapter host. The list is fixed by hand. A
// subject that the inventory drops, or holds with other adapters or states, is drift: it gets an
// error and no record until this list and its checks change.

import type { Adapter, Inventory, SubjectState } from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export type Bar = 'toolbar' | 'menu';

export interface BarWatchSubject {
  readonly id: string;
  /** A constant label for errors: an error never names a path. */
  readonly label: string;
  readonly host: Host;
  readonly bar: Bar;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const subject = (host: Host, bar: Bar, id: string): BarWatchSubject => ({
  id,
  label: `${host}-${bar}`,
  host,
  bar,
  adapters: [host],
  states: ['active', 'disposed'],
});

/** The subjects, in a fixed order. */
export const BAR_WATCH_SUBJECTS: readonly BarWatchSubject[] = [
  subject(
    'react',
    'toolbar',
    'lifecycle:react/XlsxEditorToolbarRoot:useLayoutEffect@cleanup>returns:observeToolbar'
  ),
  subject(
    'react',
    'menu',
    'lifecycle:react/XlsxEditorMenuRoot:useLayoutEffect@cleanup>returns:observeMenuBar'
  ),
  subject(
    'vue',
    'toolbar',
    'lifecycle:vue/XlsxEditorToolbarRoot:onCleanup@watch>returns:observeToolbar'
  ),
  subject('vue', 'menu', 'lifecycle:vue/XlsxEditorMenuRoot:onCleanup@watch>returns:observeMenuBar'),
];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another source, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  for (const s of BAR_WATCH_SUBJECTS) {
    const found = head.routes.find((r) => r.id === s.id);
    const code = !found
      ? 'missing subject'
      : found.source !== 'lifecycle' ||
          !same(found.adapters, s.adapters) ||
          !same(found.states, s.states)
        ? 'changed adapters or states'
        : null;
    if (!code) continue;
    errors.push(`bar-watch: ${code} ${s.label}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
