// The core checks of the listeners that keep a refusal in view (`keepRefusalInView`,
// `packages/core/src/editor/refusal-lift.ts`). The status strip is below the grid, so an on-screen
// keyboard or the end of the window can hide it. The refusal then follows the resize and the scroll
// of the visual viewport, and each scroll of the page. When the refusal goes, the listeners go. The
// checks run the real function over boxes in a simulated window of its own, in the runner's process,
// on every call.
//
// Each `want` was written from the comments of the function, not from a run. The control of each
// site gives it a target that drops its event.

import { createHash } from 'node:crypto';
import { Window } from 'happy-dom';
import { keepRefusalInView } from '../../../../packages/core/src/editor/refusal-lift.ts';
import { subjectsOf, type Inventory, type OutcomeEvidence } from '../../action-inventory/index.ts';

const STATES = ['active', 'inactive', 'reopened', 'disposed'] as const;
const site = (n: number) =>
  `consumer:packages/core/src/editor/refusal-lift.ts#keepRefusalInView:adapter.addEventListener:${n}`;
/** The listeners of the function, in the order of its source. */
export const LIFT_SITES = [
  { event: 'viewport resize', id: site(1) },
  { event: 'viewport scroll', id: site(2) },
  { event: 'page scroll', id: site(3) },
] as const;
export type LiftEvent = (typeof LIFT_SITES)[number]['event'];

type Step = 'show' | 'hide' | 'move';
interface Want {
  /** The top of the refusal after each step, in window pixels. */
  readonly tops: readonly number[];
  /** The listeners of the event after the steps. */
  readonly listeners: number;
}
export interface LiftCase {
  readonly name: string;
  readonly state: (typeof STATES)[number];
  readonly steps: readonly Step[];
  readonly want: Want;
}

const NAME = 'grid-double-click.lift';
/** The refusal is 28 pixels high, at 700 in the strip. The window ends at 768, then at 420. */
const [PLACE, SIZE, FULL, SHORT] = [700, 28, 768, 420];
const UP = SHORT - SIZE;
export const LIFT_CASES: readonly LiftCase[] = [
  {
    name: 'follows',
    state: 'active',
    steps: ['show', 'move', 'move'],
    want: { tops: [PLACE, UP, PLACE], listeners: 1 },
  },
  {
    name: 'no-refusal',
    state: 'inactive',
    steps: ['move'],
    want: { tops: [PLACE], listeners: 0 },
  },
  {
    name: 'next-refusal',
    state: 'reopened',
    steps: ['show', 'hide', 'show', 'move'],
    want: { tops: [PLACE, PLACE, PLACE, UP], listeners: 1 },
  },
  {
    name: 'gone',
    state: 'disposed',
    steps: ['show', 'move', 'hide'],
    want: { tops: [PLACE, UP, PLACE], listeners: 0 },
  },
];
/** Without its event, the refusal stays out of view. */
export const LIFT_CONTROL: LiftCase = {
  ...LIFT_CASES[0]!,
  name: 'control.deaf',
  want: { tops: [PLACE, PLACE, PLACE], listeners: 0 },
};

/** Runs the steps of a case for one event. A `deaf` target drops the listener of the event. */
export function observeLift(event: LiftEvent, k: LiftCase, deaf = k === LIFT_CONTROL): Want {
  const win = new Window({ height: FULL });
  const doc = win.document as unknown as Document;
  const frames: (() => void)[] = [];
  const seen = new win.EventTarget() as unknown as EventTarget;
  Object.assign(seen, { offsetTop: 0, height: FULL });
  Object.assign(win, {
    requestAnimationFrame: (run: () => void) => frames.push(run),
    cancelAnimationFrame: () => void frames.splice(0),
    // The listeners alone answer here.
    ResizeObserver: undefined,
  });
  Object.defineProperty(win, 'visualViewport', { value: seen });
  const [on, type] = event.split(' ') as ['viewport' | 'page', string];
  const target: EventTarget = on === 'page' ? doc : seen;
  const held = new Set<unknown>();
  const { addEventListener: add, removeEventListener: remove } = target;
  target.addEventListener = (name: string, ...rest: [never, never]) => {
    if (name === type) {
      if (deaf) return;
      held.add(rest[0]);
    }
    add.call(target, name, ...rest);
  };
  target.removeEventListener = (name: string, ...rest: [never, never]) => {
    if (name === type) held.delete(rest[0]);
    remove.call(target, name, ...rest);
  };
  doc.body.innerHTML =
    '<div class="xlsx-editor"><div class="xlsx-canvas"></div><div class="xlsx-status-strip">' +
    '<div class="xlsx-refusal"></div></div></div>';
  const refusal = doc.querySelector('.xlsx-refusal') as HTMLElement;
  const box = (top: number, height: number) => ({ top, height, bottom: top + height }) as DOMRect;
  (doc.querySelector('.xlsx-canvas') as HTMLElement).getBoundingClientRect = () => box(100, 600);
  refusal.getBoundingClientRect = () =>
    box(PLACE + (Number.parseFloat(refusal.style.top) || 0), SIZE);
  const settle = () => {
    for (let i = 0; i < 3; i += 1) for (const run of frames.splice(0)) run();
  };
  let stop = () => {};
  let short = false;
  const tops: number[] = [];
  for (const step of k.steps) {
    if (step === 'show') stop = keepRefusalInView(refusal);
    else if (step === 'hide') stop();
    settle();
    if (step === 'move') {
      short = !short;
      Object.assign(seen, { height: short ? SHORT : FULL });
      target.dispatchEvent(new win.Event(type) as unknown as Event);
      settle();
    }
    tops.push(refusal.getBoundingClientRect().top);
  }
  const listeners = held.size;
  stop();
  void win.happyDOM.close();
  return { tops, listeners };
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (o: Want) => `v-${digest([o.tops, o.listeners]).slice(0, 40)}`;

/** The records of the sites, bound to `head`. An error gives no record. */
export function liftRecords(
  head: Inventory,
  observe: (event: LiftEvent, k: LiftCase) => Want = observeLift
): { records: OutcomeEvidence[]; errors: string[] } {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const { event, id } of LIFT_SITES) {
    const check = (k: LiftCase) => `${NAME}.${event.replace(' ', '-')}.${k.name}`;
    const s = subjects.get(id);
    if (s?.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== STATES.join())
      return { records: [], errors: [`${NAME}: the inventory does not list a site as covered`] };
    for (const k of [...LIFT_CASES, LIFT_CONTROL])
      if (outcome(observe(event, k)) !== outcome(k.want))
        errors.push(`${check(k)}: outcome is not verified`);
    for (const k of LIFT_CASES)
      records.push({
        subject: { kind: s.kind, id },
        fingerprint: s.fingerprint,
        check: check(k),
        adapter: 'core',
        state: k.state,
        inputDigest: digest([check(k), k.state, k.steps]),
        expected: outcome(k.want),
        actual: outcome(k.want),
      });
  }
  return errors.length > 0 ? { records: [], errors } : { records, errors };
}
