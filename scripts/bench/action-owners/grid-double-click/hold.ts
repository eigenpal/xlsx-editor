// The core checks of the window listener of the held status strip (`StripHold.start`,
// `packages/core/src/editor/strip-hold.ts`). A press on the grid holds the height of the strip, so
// a message of the press moves no cell under the pointer. When the window loses the focus, the
// hold ends, and the listener goes. The checks run the real class over a strip in a simulated
// window of its own, in the runner's process, on every call.
//
// Each `want` was written from the comments of the class, not from a run. The control gives the
// strip a window that drops the listener.

import { createHash } from 'node:crypto';
import { Window } from 'happy-dom';
import { StripHold } from '../../../../packages/core/src/editor/strip-hold.ts';
import { subjectsOf, type Inventory, type OutcomeEvidence } from '../../action-inventory/index.ts';

/** The inventory site. */
export const HOLD_SITE =
  'consumer:packages/core/src/editor/strip-hold.ts#StripHold.start:adapter.addEventListener:1';
const STATES = ['active', 'inactive', 'reopened', 'disposed'] as const;

type Step = 'start' | 'end' | 'blur';
export interface HoldCase {
  readonly check: string;
  readonly state: (typeof STATES)[number];
  readonly steps: readonly Step[];
  /** The window drops the listener. */
  readonly deaf?: true;
  readonly want: {
    /** How often the window told the owner of the hold to end it. */
    readonly left: number;
    /** The window listeners of the hold after the steps. */
    readonly listeners: number;
    readonly held: boolean;
  };
}

const NAME = 'grid-double-click.hold';
const ENDED = { left: 0, listeners: 0, held: false };
export const HOLD_CASES: readonly HoldCase[] = [
  {
    check: `${NAME}.blur-ends`,
    state: 'active',
    steps: ['start', 'blur', 'blur'],
    want: { ...ENDED, left: 1 },
  },
  { check: `${NAME}.no-hold`, state: 'inactive', steps: ['blur'], want: ENDED },
  {
    check: `${NAME}.next-press`,
    state: 'reopened',
    steps: ['start', 'end', 'start', 'blur'],
    want: { ...ENDED, left: 1 },
  },
  { check: `${NAME}.released`, state: 'disposed', steps: ['start', 'end', 'blur'], want: ENDED },
];
/** Without its listener, the hold stays. */
export const HOLD_CONTROL: HoldCase = {
  ...HOLD_CASES[0]!,
  check: `${NAME}.control.deaf`,
  deaf: true,
  want: { left: 0, listeners: 0, held: true },
};

/** Runs the steps of a case on a strip in a window of its own. */
export function observeHold(k: HoldCase): HoldCase['want'] {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const editor = doc.createElement('div');
  editor.className = 'xlsx-editor';
  const strip = doc.createElement('div');
  strip.className = 'xlsx-status-strip';
  strip.style.height = '24px';
  const stage = doc.createElement('div');
  editor.append(strip, stage);
  doc.body.append(editor);
  const held = new Set<unknown>();
  const target = win as unknown as EventTarget;
  const { addEventListener: add, removeEventListener: remove } = target;
  target.addEventListener = (type: string, ...rest: [never, never]) => {
    if (k.deaf) return;
    held.add(rest[0]);
    add.call(target, type, ...rest);
  };
  target.removeEventListener = (type: string, ...rest: [never, never]) => {
    held.delete(rest[0]);
    remove.call(target, type, ...rest);
  };
  let left = 0;
  const hold = new StripHold(() => {
    left += 1;
    hold.end();
  });
  for (const step of k.steps)
    if (step === 'start') hold.start(stage);
    else if (step === 'end') hold.end();
    else win.dispatchEvent(new win.Event('blur'));
  const result = { left, listeners: held.size, held: strip.hasAttribute('data-held') };
  void win.happyDOM.close();
  return result;
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (o: HoldCase['want']) => `v-${digest([o.left, o.listeners, o.held]).slice(0, 40)}`;

/** The records of the site, bound to `head`. An error gives no record. */
export function holdRecords(
  head: Inventory,
  observe: (k: HoldCase) => HoldCase['want'] = observeHold
): { records: OutcomeEvidence[]; errors: string[] } {
  const s = subjectsOf(head).get(HOLD_SITE);
  if (s?.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== STATES.join())
    return { records: [], errors: [`${NAME}: the inventory does not list the site as covered`] };
  const errors = [...HOLD_CASES, HOLD_CONTROL]
    .filter((k) => outcome(observe(k)) !== outcome(k.want))
    .map((k) => `${k.check}: outcome is not verified`);
  if (errors.length > 0) return { records: [], errors };
  const records = HOLD_CASES.map((k) => ({
    subject: { kind: s.kind, id: HOLD_SITE },
    fingerprint: s.fingerprint,
    check: k.check,
    adapter: 'core' as const,
    state: k.state,
    inputDigest: digest([k.check, k.state, k.steps]),
    expected: outcome(k.want),
    actual: outcome(k.want),
  }));
  return { records, errors: [] };
}
