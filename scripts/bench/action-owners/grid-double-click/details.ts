// The core checks of the document listeners of the open message texts (`StripDetails.#open`,
// `packages/core/src/editor/strip-details.ts`). The full texts cover cells of the grid. So a key
// or a scroll outside them closes them, and one inside them does not. The listeners go when the
// texts close, and when the editor goes. The checks run the real binding over a strip in a
// simulated window of its own, in the runner's process, on every call.
//
// Each `want` was written from the comments of the module, not from a run. Each site has two
// controls: `deaf` drops its listener, and `kept` never removes it.

import { createHash } from 'node:crypto';
import { Window } from 'happy-dom';
import { listener } from '../../../../packages/core/src/editor/grid-surface.ts';
import { bindStripDetails } from '../../../../packages/core/src/editor/strip-details.ts';
import { subjectsOf, type Inventory, type OutcomeEvidence } from '../../action-inventory/index.ts';

const STATES = ['active', 'inactive', 'reopened', 'disposed'] as const;
const site = (n: number) =>
  `consumer:packages/core/src/editor/strip-details.ts#StripDetails.#open:adapter.addEventListener:${n}`;
/** The listeners of the open texts, in the order of the source. */
export const DETAILS_SITES = [
  { event: 'keydown', id: site(1) },
  { event: 'scroll', id: site(2) },
] as const;
export type DetailsEvent = (typeof DETAILS_SITES)[number]['event'];

/** `press` is a click on the button, and `end` is the end of the editor. */
type Step = 'press' | 'inside' | 'outside' | 'end';
interface Want {
  /** Whether the full texts are open after each step. */
  readonly open: readonly boolean[];
  /** The listeners of the site after each step. */
  readonly listeners: readonly number[];
}
export interface DetailsCase {
  readonly name: string;
  readonly state: (typeof STATES)[number];
  readonly steps: readonly Step[];
  readonly fault?: 'deaf' | 'kept';
  readonly want: Want;
}

const NAME = 'grid-double-click.details';
export const DETAILS_CASES: readonly DetailsCase[] = [
  {
    name: 'closes',
    state: 'active',
    steps: ['press', 'inside', 'outside'],
    want: { open: [true, true, false], listeners: [1, 1, 0] },
  },
  {
    name: 'not-open',
    state: 'inactive',
    steps: ['outside', 'inside'],
    want: { open: [false, false], listeners: [0, 0] },
  },
  {
    name: 'next-open',
    state: 'reopened',
    steps: ['press', 'press', 'press', 'outside'],
    want: { open: [true, false, true, false], listeners: [1, 0, 1, 0] },
  },
  {
    name: 'gone',
    state: 'disposed',
    steps: ['press', 'end', 'outside'],
    want: { open: [true, false, false], listeners: [1, 0, 0] },
  },
];
export const DETAILS_CONTROLS: readonly DetailsCase[] = [
  {
    ...DETAILS_CASES[0]!,
    name: 'control.deaf',
    fault: 'deaf',
    want: { open: [true, true, true], listeners: [0, 0, 0] },
  },
  {
    ...DETAILS_CASES[3]!,
    name: 'control.kept',
    fault: 'kept',
    want: { open: [true, false, false], listeners: [1, 1, 1] },
  },
];

/** Runs the steps of a case for one event, over a strip whose message shows its short text. */
export function observeDetails(event: DetailsEvent, k: DetailsCase): Want {
  const win = new Window();
  const doc = win.document as unknown as Document;
  doc.body.innerHTML =
    '<div><div class="xlsx-canvas"><div class="xlsx-scroller"></div></div>' +
    '<div class="xlsx-status-strip"><div class="xlsx-notice" data-short>Short</div>' +
    '<button class="xlsx-status-more" hidden></button></div></div>';
  const q = (s: string) => doc.querySelector(s) as HTMLElement;
  const [scroller, strip, more] = [
    q('.xlsx-scroller'),
    q('.xlsx-status-strip'),
    q('.xlsx-status-more'),
  ];
  const held = new Set<unknown>();
  const { addEventListener: add, removeEventListener: remove } = doc;
  // The site adds its listener first. The Escape of the texts has a later one of its own
  // (`listenForPopupEscape`), which stays as it is.
  let mine = false;
  doc.addEventListener = (type: string, ...rest: [never, never]) => {
    if (type === event && mine) {
      mine = false;
      if (k.fault === 'deaf') return;
      held.add(rest[0]);
    }
    add.call(doc, type, ...rest);
  };
  doc.removeEventListener = (type: string, ...rest: [never, never]) => {
    if (held.has(rest[0])) {
      if (k.fault === 'kept') return;
      held.delete(rest[0]);
    }
    remove.call(doc, type, ...rest);
  };
  const cleanups: (() => void)[] = [];
  bindStripDetails(listener(cleanups), cleanups, scroller, () => null);
  if (more.hidden) throw new Error('no-button');
  const send = (on: Element, type: string, init: object = {}) => {
    const Type =
      type === 'keydown' ? win.KeyboardEvent : type === 'click' ? win.MouseEvent : win.Event;
    on.dispatchEvent(new Type(type, { bubbles: type !== 'scroll', ...init }) as unknown as Event);
  };
  const open: boolean[] = [];
  const listeners: number[] = [];
  for (const step of k.steps) {
    if (step === 'press') {
      mine = true;
      send(more, 'click');
    } else if (step === 'end') for (const end of cleanups.splice(0)) end();
    else send(step === 'inside' ? strip : scroller, event, { key: 'ArrowDown' });
    open.push(strip.hasAttribute('data-open'));
    listeners.push(held.size);
  }
  for (const end of cleanups) end();
  void win.happyDOM.close();
  return { open, listeners };
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (o: Want) => `v-${digest([o.open, o.listeners]).slice(0, 40)}`;

/** The records of the sites, bound to `head`. An error gives no record. */
export function detailsRecords(
  head: Inventory,
  observe: typeof observeDetails = observeDetails
): { records: OutcomeEvidence[]; errors: string[] } {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const { event, id } of DETAILS_SITES) {
    const check = (k: DetailsCase) => `${NAME}.${event}.${k.name}`;
    const s = subjects.get(id);
    if (s?.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== STATES.join())
      return { records: [], errors: [`${NAME}: the inventory does not list a site as covered`] };
    for (const k of [...DETAILS_CASES, ...DETAILS_CONTROLS])
      if (outcome(observe(event, k)) !== outcome(k.want))
        errors.push(`${check(k)}: outcome is not verified`);
    for (const k of DETAILS_CASES)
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
