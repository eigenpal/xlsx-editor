// The inventory subjects of the height of the formula bar's content field, written out by hand: the
// pointer and the keys of the control (`FormulaHeight`), the keys of the field that change the
// height (`stepFormulaHeight`), the Escape listener of a drag, the cleanup of the control, and the
// keys of the field in each adapter, which run after the height took its own.
//
// The routes of `core/editor` run under both adapters, so each host needs its own records. A
// subject that the inventory drops, or holds as another kind or with other adapters or states, is
// drift: it gets an error and no record until this list and its checks change. A key binding with
// no name has only its position in the handler as an ID, so another binding can take that ID. Each
// one has a `source`: the fingerprint of the binding that its checks were written for.

import {
  subjectsOf,
  type Inventory,
  type SubjectKind,
  type SubjectState,
} from '../../action-inventory/index.ts';

export type Host = 'react' | 'vue';
export const HOSTS: readonly Host[] = ['react', 'vue'];
export type Runtime = Host | 'core';

export interface HeightSubject {
  /** The short name of the subject, used in check IDs and errors. Never a path. */
  readonly key: string;
  readonly kind: SubjectKind;
  readonly id: string;
  readonly runtimes: readonly Runtime[];
  readonly states: readonly SubjectState[];
  readonly source?: string;
}

const FILE = 'packages/core/src/editor/formula-height.ts';

const route = (key: string, id: string, runtimes: readonly Runtime[] = HOSTS): HeightSubject => ({
  key,
  kind: 'route',
  id,
  runtimes,
  states: ['editable', 'read-only'],
});
const control = (key: string, event: string, call: string): HeightSubject =>
  route(key, `pointer:core/FormulaHeight.constructor:${event}@handle>this.#${call}(_)`);
const press = (key: string, binding: string): HeightSubject => route(key, `key:core/${binding}`);
const dynamic = (key: string, site: string, source: string): HeightSubject => ({
  key,
  kind: 'dynamic',
  id: `dynamic:${FILE}#${site}`,
  runtimes: HOSTS,
  states: ['active'],
  source,
});

/** The keys of the field that each adapter handles after the keys of the height. */
const FIELD_KEYS = [
  ['enter', 'Enter', 'commitEdit(down)'],
  ['shift-enter', 'Shift+Enter', 'commitEdit(up)'],
  ['tab', 'Tab', 'commitEdit(right)'],
  ['shift-tab', 'Shift+Tab', 'commitEdit(left)'],
  ['escape-cancel', 'Escape?expr', 'cancelEdit()'],
  ['escape-cancel-second', 'Escape?expr&readOnly', 'cancelEdit()'],
  ['escape-leave', 'Escape', 'focus()'],
  ['escape-leave-second', 'Escape?readOnly', 'focus()'],
] as const;
const fieldKeys = (host: Host): HeightSubject[] => {
  const [handler, editor] =
    host === 'react' ? ['FormulaBarPart/onKeyDown', 'editor'] : ['FormulaBar/onKeydown', 'ed'];
  return FIELD_KEYS.map(([key, chord, call]) =>
    route(`${host}-${key}`, `key:${host}/${handler}:${chord}>${editor}.${call}`, [host])
  );
};

/** The subjects, in a fixed order. */
export const HEIGHT_SUBJECTS: readonly HeightSubject[] = [
  control('press', 'pointerdown', 'down'),
  control('move', 'pointermove', 'move'),
  control('release', 'pointerup', 'up'),
  control('cancel', 'pointercancel', 'lost'),
  control('lost', 'lostpointercapture', 'lost'),
  control('click', 'click', 'click'),
  press('drag-escape-take', 'FormulaHeight.#down:Escape>take(_)'),
  press('drag-escape-back', 'FormulaHeight.#down:Escape>this.#end(_)'),
  press('escape-take', 'FormulaHeight.#key:Escape>take(_)'),
  press('escape-grid', 'FormulaHeight.#key:Escape>this.#editor.focus()'),
  press('escape-field', 'FormulaHeight.#key:Escape?editing>this.#field.focus(_)'),
  press('field-up', 'stepFormulaHeight:Ctrl+ArrowUp>height.expand(_)'),
  // Control with Down: `height.expand(down)` after the guard of both keys.
  dynamic(
    'field-down',
    'stepFormulaHeight:unresolved-key-binding:1',
    '9b8a2cbb5bdb56b3aad708d729769422f0247685e95e7a73701cb052b3d6cc0c'
  ),
  // The keys of the control read a table by name. In turn: `take(e)`, `this.#choose(to())`, and
  // the limit of the room of now, `this.#measure()`.
  dynamic(
    'control-take',
    'FormulaHeight.#key:unresolved-key-binding:1',
    '83d61d36adf31acb8b2ec0a16f6d616196aeeb794071b1390a421cb0ef8f4b4b'
  ),
  dynamic(
    'control-rows',
    'FormulaHeight.#key:unresolved-key-binding:2',
    '09cc13c1ddbdc7f56827c42a6e752a6fad82e072d791377877d90c4260dbe2ce'
  ),
  dynamic(
    'control-limit',
    'FormulaHeight.#key:unresolved-key-binding:3',
    '2186c43b4aad4f52818cfb1eaa2d1a5738f76ed0aa0966014fee22a50f6daee0'
  ),
  {
    key: 'destroy',
    kind: 'route',
    id: 'lifecycle:core/FormulaHeight:destroy>FormulaHeight.destroy',
    runtimes: HOSTS,
    states: ['active', 'disposed'],
  },
  {
    key: 'drag-listener',
    kind: 'consumer',
    id: `consumer:${FILE}#FormulaHeight.#down:adapter.addEventListener:1`,
    runtimes: ['core'],
    states: ['active', 'inactive', 'reopened', 'disposed'],
  },
  ...HOSTS.flatMap(fieldKeys),
];

export const subjectOf = (key: string): HeightSubject | undefined =>
  HEIGHT_SUBJECTS.find((s) => s.key === key);

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, states or binding. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  const subjects = subjectsOf(head);
  for (const s of HEIGHT_SUBJECTS) {
    const found = subjects.get(s.id);
    const code = !found
      ? 'missing subject'
      : found.kind !== s.kind || !same(found.adapters, s.runtimes) || !same(found.states, s.states)
        ? 'changed kind, adapters or states'
        : s.source !== undefined && found.fingerprint !== s.source
          ? 'changed source'
          : null;
    if (!code) continue;
    errors.push(`formula-height: ${code} ${s.key}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
