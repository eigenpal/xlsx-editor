// The inventory subjects of the save key cleanup: the effect or watch cleanup of each bar that
// listens for Control or Command and S (`listenSaveKey`), in each adapter host. The list is fixed
// by hand. A subject that the inventory drops, or holds with other adapters or states, is drift:
// it gets an error and no record until this list and its checks change.

import type { Adapter, Inventory, SubjectState } from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export type Bar = 'toolbar' | 'menu';

export interface SaveKeySubject {
  readonly id: string;
  /** A constant label for errors: an error never names a path. */
  readonly label: string;
  readonly host: Host;
  readonly bar: Bar;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const subject = (host: Host, bar: Bar, id: string): SaveKeySubject => ({
  id,
  label: `${host}-${bar}`,
  host,
  bar,
  adapters: [host],
  states: ['active', 'disposed'],
});

/** The subjects, in a fixed order. */
export const SAVE_KEY_SUBJECTS: readonly SaveKeySubject[] = [
  subject(
    'react',
    'toolbar',
    'lifecycle:react/XlsxEditorToolbarRoot:useEffect@cleanup>returns:listenSaveKey'
  ),
  subject(
    'react',
    'menu',
    'lifecycle:react/XlsxEditorMenuRoot:useEffect@cleanup>returns:listenSaveKey'
  ),
  subject(
    'vue',
    'toolbar',
    'lifecycle:vue/XlsxEditorToolbarRoot:onCleanup@watch>returns:listenSaveKey'
  ),
  subject('vue', 'menu', 'lifecycle:vue/XlsxEditorMenuRoot:onCleanup@watch>returns:listenSaveKey'),
];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  for (const s of SAVE_KEY_SUBJECTS) {
    const found = head.routes.find((r) => r.id === s.id);
    const code = !found
      ? 'missing subject'
      : found.source !== 'lifecycle' ||
          !same(found.adapters, s.adapters) ||
          !same(found.states, s.states)
        ? 'changed adapters or states'
        : null;
    if (!code) continue;
    errors.push(`save-keys: ${code} ${s.label}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
