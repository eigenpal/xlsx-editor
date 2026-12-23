// The inventory subjects of the caret line of the formula bar's content field: the press on the
// box around the field in each adapter host, and in the Vue host the release in the field and the
// cleanup of the document's `selectionchange` listener. The React host has no such release or
// listener of its own: React's `onSelect` covers both. The list is fixed by hand. A subject that
// the inventory drops, or holds with another source, adapters or states, is drift: it gets an
// error and no record until this list and its checks change.

import type { Inventory, SubjectState } from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export type Part = 'press' | 'release' | 'cleanup';

export interface FieldCaretSubject {
  readonly id: string;
  /** A constant label for errors: an error never names a path. */
  readonly label: string;
  readonly host: Host;
  readonly part: Part;
  readonly source: 'pointer' | 'lifecycle';
  readonly states: readonly SubjectState[];
}

const subject = (host: Host, part: Part, id: string): FieldCaretSubject => ({
  id,
  label: `${host}-${part}`,
  host,
  part,
  source: part === 'cleanup' ? 'lifecycle' : 'pointer',
  states: part === 'cleanup' ? ['active', 'disposed'] : ['editable', 'read-only'],
});

/** The subjects, in a fixed order. */
export const FIELD_CARET_SUBJECTS: readonly FieldCaretSubject[] = [
  subject(
    'react',
    'press',
    'pointer:react/FormulaBarPart:mousedown@div.xlsx-cell-content-box>pressFieldBox(_,_)'
  ),
  subject(
    'vue',
    'press',
    'pointer:vue/FormulaBar:mousedown@div.xlsx-cell-content-box>pressFieldBox(_,_)'
  ),
  subject('vue', 'release', 'pointer:vue/FormulaBar:mouseup@textarea.xlsx-cell-content>showLine'),
  subject('vue', 'cleanup', 'lifecycle:vue/FormulaBar:onBeforeUnmount@scope>inline'),
];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another source, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  for (const s of FIELD_CARET_SUBJECTS) {
    const found = head.routes.find((r) => r.id === s.id);
    const code = !found
      ? 'missing subject'
      : found.source !== s.source ||
          !same(found.adapters, [s.host]) ||
          !same(found.states, s.states)
        ? 'changed source, adapters or states'
        : null;
    if (!code) continue;
    errors.push(`field-caret: ${code} ${s.label}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
