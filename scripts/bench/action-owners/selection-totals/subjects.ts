// The inventory subjects of the selection totals, written out by hand: the two reads of
// `readSelectionTotals` (`packages/core/src/editor/selection-totals.ts`), and the press on the
// totals in each adapter. A subject that the inventory drops, or holds as another kind or with
// other adapters or states, is drift: it gets an error and no record until this list and its
// checks change.

import {
  subjectsOf,
  type Adapter,
  type Inventory,
  type SubjectKind,
  type SubjectState,
} from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
/** The short name of a subject, used in check IDs and errors. Never a path. */
export type SubjectKey = 'hidden' | 'index' | Host;

export interface TotalsSubject {
  readonly key: SubjectKey;
  readonly id: string;
  readonly kind: SubjectKind;
  readonly adapter: Adapter;
  readonly states: readonly SubjectState[];
}

const READER = 'consumer:packages/core/src/editor/selection-totals.ts#readSelectionTotals:';
const PRESS = ':mousedown@div.xlsx-selection-totals>keepGridFocus';

/** The subjects, in a fixed order. */
export const TOTALS_SUBJECTS: readonly TotalsSubject[] = [
  {
    key: 'hidden',
    id: `${READER}editor.hiddenLines:1`,
    kind: 'consumer',
    adapter: 'core',
    states: ['active'],
  },
  {
    key: 'index',
    id: `${READER}store.sheetIndex:1`,
    kind: 'consumer',
    adapter: 'core',
    states: ['active'],
  },
  {
    key: 'react',
    id: `pointer:react/SelectionTotalsPart${PRESS}`,
    kind: 'route',
    adapter: 'react',
    states: ['editable', 'read-only'],
  },
  {
    key: 'vue',
    id: `pointer:vue/SelectionTotals${PRESS}`,
    kind: 'route',
    adapter: 'vue',
    states: ['editable', 'read-only'],
  },
];

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; keys: Set<SubjectKey> } {
  const errors: string[] = [];
  const keys = new Set<SubjectKey>();
  const subjects = subjectsOf(head);
  for (const s of TOTALS_SUBJECTS) {
    const found = subjects.get(s.id);
    const code = !found
      ? 'missing subject'
      : found.kind !== s.kind
        ? 'changed kind'
        : found.adapters.join() !== s.adapter ||
            [...found.states].sort().join() !== [...s.states].sort().join()
          ? 'changed adapters or states'
          : null;
    if (!code) continue;
    errors.push(`selection-totals: ${code} ${s.key}`);
    keys.add(s.key);
  }
  return { errors, keys };
}
