// The inventory subjects of the cell text changes, written out by hand. The table edit work
// changed three paths:
// - the stored value and the string item of a cell (`cascade/values.ts`, `cellValue` and
//   `cellStringItem`), which now count a formula that only a processed wrapper holds
//   (`cellMayHoldFormula`), so the cached shared string index of such a cell is read;
// - the number format dialog of each adapter, whose preview reads the active cell through
//   `previewNumberFormat` and `cellValue`;
// - `CellEditor.dispose`, which now removes the refusal text of the cell editor with its input.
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
/** The short name of a subject, used in check IDs and errors. Never a path. */
export type SubjectKey = 'value' | 'item' | 'content' | 'dialog-react' | 'dialog-vue' | 'dispose';

export interface TextSubject {
  readonly key: SubjectKey;
  readonly id: string;
  readonly kind: SubjectKind;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const VALUES = 'consumer:packages/core/src/cascade/values.ts#';
const DIALOG = 'src/toolbar/NumberFormatDialog.tsx#NumberFormatDialog:store.sharedStringItems:1';

const dialog = (host: Host): TextSubject => ({
  key: `dialog-${host}`,
  id: `consumer:packages/${host}/${DIALOG}`,
  kind: 'consumer',
  adapters: [host],
  states: ['active', 'inactive'],
});

/** The subjects, in a fixed order. */
export const TEXT_SUBJECTS: readonly TextSubject[] = [
  {
    key: 'value',
    id: `${VALUES}cellValue:store.sharedStringItems:1`,
    kind: 'consumer',
    adapters: ['core'],
    states: ['active'],
  },
  {
    key: 'item',
    id: `${VALUES}cellStringItem:store.sharedStringItems:1`,
    kind: 'consumer',
    adapters: ['core'],
    states: ['active'],
  },
  {
    key: 'content',
    id: 'consumer:packages/core/src/editor/cell-content.ts#cellContent:store.sheetIndex:1',
    kind: 'consumer',
    adapters: ['core'],
    states: ['active'],
  },
  dialog('react'),
  dialog('vue'),
  {
    key: 'dispose',
    id: 'lifecycle:core/CellEditor:dispose>CellEditor.dispose',
    kind: 'route',
    adapters: ['react', 'vue'],
    states: ['active', 'disposed'],
  },
];

export const SUBJECT_BY_KEY: ReadonlyMap<SubjectKey, TextSubject> = new Map(
  TEXT_SUBJECTS.map((s) => [s.key, s])
);

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; keys: Set<SubjectKey> } {
  const errors: string[] = [];
  const keys = new Set<SubjectKey>();
  const subjects = subjectsOf(head);
  for (const s of TEXT_SUBJECTS) {
    const found = subjects.get(s.id);
    const code = !found
      ? 'missing subject'
      : found.kind !== s.kind
        ? 'changed kind'
        : !same(found.adapters, s.adapters) || !same(found.states, s.states)
          ? 'changed adapters or states'
          : null;
    if (!code) continue;
    errors.push(`cell-text: ${code} ${s.key}`);
    keys.add(s.key);
  }
  return { errors, keys };
}
