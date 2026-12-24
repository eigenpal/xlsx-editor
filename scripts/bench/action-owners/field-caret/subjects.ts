// Both adapters handle presses on the box around the formula field. One adapter
// handles the release and listens for selectionchange. The other uses onSelect.
// The list includes that listener and its cleanup. A subject that
// the inventory drops, or holds with another source, adapters or states, is drift: it gets an
// error and no record until this list and its checks change.

import type { Inventory, SubjectState } from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export type Part = 'press' | 'release' | 'cleanup' | 'listener';

export interface FieldCaretSubject {
  readonly id: string;
  /** A constant label for errors: an error never names a path. */
  readonly label: string;
  readonly host: Host;
  readonly part: Part;
  /** The source of a route, or `consumer` for a site that is no route. */
  readonly source: 'pointer' | 'lifecycle' | 'consumer';
  readonly states: readonly SubjectState[];
}

const KINDS: Readonly<Record<Part, Pick<FieldCaretSubject, 'source' | 'states'>>> = {
  press: { source: 'pointer', states: ['editable', 'read-only'] },
  release: { source: 'pointer', states: ['editable', 'read-only'] },
  cleanup: { source: 'lifecycle', states: ['active', 'disposed'] },
  listener: { source: 'consumer', states: ['active', 'inactive', 'reopened', 'disposed'] },
};
const subject = (host: Host, part: Part, id: string): FieldCaretSubject => ({
  id,
  label: `${host}-${part}`,
  host,
  part,
  ...KINDS[part],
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
  subject(
    'vue',
    'listener',
    'consumer:packages/vue/src/FormulaBar.tsx#FormulaBar:adapter.addEventListener:1'
  ),
];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another source, adapters, or states. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  for (const s of FIELD_CARET_SUBJECTS) {
    const site = head.consumers.find((c) => c.id === s.id);
    const found = site
      ? { ...site, source: 'consumer' as const }
      : head.routes.find((r) => r.id === s.id);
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
