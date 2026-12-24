// The inventory subjects of the live help of an open formula edit, written out by hand: the grid
// gestures and the keys of `FormulaDraft`, the pointer over the marked text (`FormulaInk`) and
// over the function list (`FormulaMenu`), the listeners of the three and of the two fields
// (`followFormulaField`), the subscription of the draft, the caret listener of the Vue formula bar,
// the sheet change that keeps a started reference, the keys of the cell editor that name no key in
// the source, and the read of the stored cells for a pick at the edge of the data.
//
// The routes of `core/editor` run under both adapters, so each host needs its own records. A
// subject that the inventory drops, or holds as another kind or with other adapters or states, is
// drift: it gets an error and no record until this list and its checks change. A key binding with no
// name has only its position in the handler as an ID, so another binding can take that ID. Each one
// with a `source` is drift too when the inventory gives its guard and its call another fingerprint.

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

export interface DraftSubject {
  /** The short name of the subject, used in check IDs and errors. Never a path. */
  readonly key: string;
  readonly kind: SubjectKind;
  readonly id: string;
  readonly runtimes: readonly Runtime[];
  readonly states: readonly SubjectState[];
  /** The fingerprint of the binding that the checks were written for. */
  readonly source?: string;
}

const DRAFT = 'packages/core/src/editor/formula-draft.ts#FormulaDraft';
const CELL = 'packages/core/src/editor/cell-editor.ts#CellEditor';
const PICK = 'packages/core/src/editor/formula-arrows.ts#FormulaArrows.#pick';
const FIELD = 'packages/core/src/editor/formula-field.ts#followFormulaField';
const INK = 'packages/core/src/editor/formula-ink.ts#FormulaInk';
const MENU = 'packages/core/src/editor/formula-menu.ts#FormulaMenu';

const route = (key: string, id: string): DraftSubject => ({
  key,
  kind: 'route',
  id,
  runtimes: HOSTS,
  states: ['editable', 'read-only'],
});
const stage = (key: string, event: string, handler: string): DraftSubject =>
  route(key, `pointer:core/FormulaDraft.attach:${event}@stage?capture>${handler}`);
const panel = (key: string, event: string, handler: string): DraftSubject =>
  route(key, `pointer:core/FormulaMenu.#listen:${event}@panel>${handler}`);
const press = (key: string, chord: string, call: string): DraftSubject =>
  route(key, `key:core/FormulaDraft.#key:${chord}>${call}`);
const dynamic = (key: string, id: string): DraftSubject => ({
  key,
  kind: 'dynamic',
  id: `dynamic:${id}`,
  runtimes: HOSTS,
  states: ['active'],
});
const keyGuard = (key: string, id: string, source: string): DraftSubject => ({
  ...dynamic(key, id),
  source,
});
const reader = (key: string, id: string): DraftSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:${id}:1`,
  runtimes: ['core'],
  states: ['active'],
});
const listener = (key: string, id: string, runtime: Runtime = 'core'): DraftSubject => ({
  key,
  kind: 'consumer',
  id: `consumer:${id}:1`,
  runtimes: [runtime],
  states: ['active', 'inactive', 'reopened', 'disposed'],
});

/** The subjects, in a fixed order. */
export const DRAFT_SUBJECTS: readonly DraftSubject[] = [
  stage('press', 'pointerdown', 'this.#down(_)'),
  stage('move', 'pointermove', 'this.#move(_)'),
  stage('release', 'pointerup', 'this.#up(_)'),
  stage('cancel', 'pointercancel', 'this.#lost(_)'),
  stage('lost', 'lostpointercapture', 'this.#lost(_)'),
  stage('leave', 'pointerleave', 'inline'),
  stage('mousedown', 'mousedown', 'inline'),
  stage('double', 'dblclick', 'inline'),
  route('text-hover', 'pointer:core/FormulaInk.#listen:pointermove@input>this.#move(_)'),
  panel('row-click', 'click', 'inline'),
  panel('row-mousedown', 'mousedown', 'inline'),
  panel('row-press', 'pointerdown', 'event.stopPropagation()'),
  panel('row-hover', 'pointermove', 'inline'),
  panel('row-leave', 'pointerleave', 'this.#hover(null)'),
  press('arrow-down-take', 'ArrowDown', 'take(_)'),
  press('arrow-down-step', 'ArrowDown', 'this.#menu.step(_)'),
  press('arrow-up-take', 'ArrowUp', 'take(_)'),
  press('arrow-up-step', 'ArrowUp', 'this.#menu.step(_)'),
  press('enter-take', 'Enter', 'take(_)'),
  press('enter-accept', 'Enter', 'this.#accept(_)'),
  press('tab-take', 'Tab', 'take(_)'),
  press('tab-accept', 'Tab', 'this.#accept(_)'),
  press('escape-list-take', 'Escape', 'take(_)'),
  press('escape-list-close', 'Escape', 'this.#refresh()'),
  press('escape-list-dismiss', 'Escape', 'this.#choices.dismiss(_)'),
  press('escape-held', 'Escape?expr&repeat', 'take(_)'),
  press('escape-drag-take', 'Escape?expr', 'take(_)'),
  press('escape-drag-hint', 'Escape?expr', 'this.#choices.dismiss(_)'),
  press('escape-drag-back', 'Escape?expr', 'this.#cancel()'),
  press('f4', 'F4?this.#toggle()', 'take(_)'),
  press('pick-keys', 'F2?this.#arrows.act()', 'take(_)'),
  // Any key after a pick with the edited cell out of the window: `this.#showPicked(_)`.
  keyGuard(
    'shown-pick',
    `${DRAFT}.#key:unresolved-key-binding:1`,
    '2f635e6b4f0f71244883d4fd236cc388d2e4ce2cfdb8d907e7cdc3de2e061574'
  ),
  // The caret keys of the cell editor with suggestions, or after a refused commit of its text:
  // `this.#edits.field?.keepCaret()`.
  keyGuard(
    'list-caret',
    `${DRAFT}.#key:unresolved-key-binding:2`,
    'ca095b56feee6ee7638dd66c1cbaa3d5e4b76a4797dcbb29fdbaad0f317b5e59'
  ),
  // A key in a cell editor out of the window: `this.#hooks.reveal()`.
  keyGuard(
    'cell-show',
    `${CELL}.#onKey:unresolved-key-binding:1`,
    '42fb6d0f54070c44a90e448c4cd7560d4ecad95df85c3a39d4d235a380924eb0'
  ),
  // The commit of an arrow key, after its guard: `this.#hooks.commit(_, arrow)`.
  keyGuard(
    'cell-arrow',
    `${CELL}.#onKey:unresolved-key-binding:2`,
    'aa15c1d66b24cfe4a7461e04ad7ef11846a413bfc5cc0ce11c8458015f7c7f3d'
  ),
  // The calls in the guards of the cell editor: the commit of F6, `#commits` and `#arrowCommit`.
  keyGuard(
    'cell-guards',
    `${CELL}.#onKey:unresolved-key-binding:3`,
    '0d5f72514d8ac09296b4b86386c6d109fc22696f6e6cf4d711ae1324167be3df'
  ),
  // The calls in the guards of the draft: `#stepHistory`, `#arrows.act`, the editor out of the
  // window, the suggestions and the refused text (`#refusal.stops`) that keep the caret keys, the
  // complete name, the hint after a pick, and `#toggle`.
  keyGuard(
    'draft-guards',
    `${DRAFT}.#key:unresolved-key-binding:3`,
    '0593df6c9946f96495e96a2e81e0c3173d02230cf8fd089cb543e224cc4a9573'
  ),
  // The stored cells that Control with an arrow key reads: `dataEdge(sheetFacts(sheetIndex(part)))`.
  reader('edge-facts', `${PICK}:editor.sheetFacts`),
  reader('edge-index', `${PICK}:store.sheetIndex`),
  // The one call that adds each listener of the marks, and the one of the list.
  dynamic('text-follow', `${INK}.#listen:unresolved-event-binding:1`),
  dynamic('list-follow', `${MENU}.#listen:unresolved-event-binding:1`),
  listener('caret', `${FIELD}:adapter.addEventListener`),
  listener('notice', `${DRAFT}.attach:editor.subscribe`),
  listener('marks', `${INK}.#listen:adapter.addEventListener`),
  listener('list', `${MENU}.#listen:adapter.addEventListener`),
  listener(
    'bar-caret',
    'packages/vue/src/FormulaBar.tsx#FormulaBar:adapter.addEventListener',
    'vue'
  ),
  {
    key: 'sheet',
    kind: 'route',
    id: 'editor-api:XlsxEditorInstance#setActiveSheet',
    runtimes: ['core'],
    states: ['editable'],
  },
];

export const subjectOf = (key: string): DraftSubject | undefined =>
  DRAFT_SUBJECTS.find((s) => s.key === key);

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().join('\n') === [...b].sort().join('\n');

/** The fixed subjects that `head` lacks, or holds as another kind, adapters, states, or binding. */
export function subjectDrift(head: Inventory): { errors: string[]; ids: Set<string> } {
  const errors: string[] = [];
  const ids = new Set<string>();
  const subjects = subjectsOf(head);
  for (const s of DRAFT_SUBJECTS) {
    const found = subjects.get(s.id);
    const adapters: readonly Adapter[] = s.runtimes;
    const code = !found
      ? 'missing subject'
      : found.kind !== s.kind || !same(found.adapters, adapters) || !same(found.states, s.states)
        ? 'changed kind, adapters or states'
        : s.source !== undefined && found.fingerprint !== s.source
          ? 'changed source'
          : null;
    if (!code) continue;
    errors.push(`formula-draft: ${code} ${s.key}`);
    ids.add(s.id);
  }
  return { errors, ids };
}
