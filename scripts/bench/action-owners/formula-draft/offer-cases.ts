// The checks of the offer to add the missing `)` characters after a refused commit, with their
// expected observations. Every expected answer is written here before a run, from the documented
// behavior of `packages/core/src/editor/formula-closing-offer.ts` and `formula-menu.ts`:
//
// - Control or Command with Enter, or a press on the offer, adds the characters. The edit stays
//   open with the caret at its end, and the workbook changes only at the next commit.
// - Escape, or a press on the cross, hides the offer. The draft, its caret and the keyboard stay,
//   and the next Escape cancels the edit. Another refused commit shows the offer again.
// - A held key does what it did at its first press, and no more. A key of an input method is not a
//   key of the offer.
// - A formula that can take the `)` at more than one place gets no offer.
//
// A `)` ends each call and each group (ECMA-376 Part 1, 18.17.2). The standard does not say how an
// editor corrects a formula: `packages/core/src/editor/__tests__/formula-closing-offer.test.ts`
// holds these rules.
//
// The argument of an adapter check is `<field>|<keys or button>|<text>`. `steps` has, for each key,
// whether a listener took it, the draft after it, and whether the offer shows.

import type { Cut } from './cuts.ts';
import type { Watched } from './listeners.ts';
import { both, edits, FREE, painted, type Row } from './rows.ts';

/** A formula with one place for its missing `)`, the formula that the offer gives, and its length. */
export const OPEN_CALL = '=SUM(B1:B3';
const CLOSED_CALL = '=SUM(B1:B3)';
const [END, CLOSED_END] = [OPEN_CALL.length, CLOSED_CALL.length];
/** A formula with two missing `)`. */
const OPEN_CALLS = '=IF(B2>0,ROUND(SUM(B1:B3),1';
/** A formula with two places for its missing `)`: after `B1` and at the end. */
export const TWO_PLACES = '=SUM(B1+C1';

const KEYS: Watched = { type: 'keydown', from: 'formula-closing-offer.ts' };
/** The panel of the popup hears a click too, in the same source: the class names the button. */
const button = (name: 'take' | 'hide'): Watched => ({
  type: 'click',
  from: 'formula-menu.ts',
  on: `xlsx-formula-menu-${name}`,
});

/** The open edit of D2 after the user took the offer, and after the user hid it. */
const TAKEN = { text: CLOSED_CALL, caret: [CLOSED_END, CLOSED_END], editing: true, cell: 'D2' };
const HIDDEN = { text: OPEN_CALL, caret: [END, END], editing: true, cell: 'D2' };
/** View mode starts only after the user cancels the refused edit, so D2 stays empty. */
const NO_EDIT = { text: '', editing: false, writes: 0 };

/** The two keys and the two buttons of the offer, as the user meets them in both fields. */
const ROUTES: readonly Row[] = [
  ...both(
    'offer-escape',
    'offer.keys',
    KEYS,
    { ...HIDDEN, steps: [[true, OPEN_CALL, false]], focus: 'bar', cost: FREE },
    { ...NO_EDIT, steps: [[true, null, false]], focus: 'grid' },
    'bar|Escape'
  ),
  // The repeats of the Escape that hid the offer keep the edit. The next press cancels it.
  {
    ...edits(
      'offer-escape',
      'offer.keys',
      KEYS,
      {
        steps: [
          [true, OPEN_CALL, false],
          [true, OPEN_CALL, false],
          [true, null, false],
        ],
        ...NO_EDIT,
        cell: 'D2',
        focus: 'grid',
        stored: '',
      },
      'cell|Escape Escape* Escape'
    ),
    name: 'cancels',
  },
  ...both(
    'offer-enter',
    'offer.keys',
    KEYS,
    { ...TAKEN, steps: [[true, CLOSED_CALL, false]], focus: 'bar', cost: painted(1) },
    { ...NO_EDIT, steps: [[true, null, false]] },
    'bar|Mod+Enter'
  ),
  // The repeats of the key that took the offer commit nothing. The next Enter writes once.
  {
    ...edits(
      'offer-enter',
      'offer.keys',
      KEYS,
      {
        steps: [
          [true, CLOSED_CALL, false],
          [true, CLOSED_CALL, false],
          [true, null, false],
        ],
        cell: 'D3',
        focus: 'grid',
        stored: CLOSED_CALL,
        writes: 1,
      },
      'cell|Mod+Enter Mod+Enter* Enter'
    ),
    name: 'commits',
  },
  // The correction is one undo step, and its undo does not bring the offer back.
  {
    ...edits(
      'offer-enter',
      'offer.keys',
      KEYS,
      {
        steps: [
          [true, CLOSED_CALL, false],
          [true, OPEN_CALL, false],
          [true, CLOSED_CALL, false],
        ],
        ...TAKEN,
        focus: 'bar',
        writes: 0,
      },
      'bar|Mod+Enter Mod+z Mod+y'
    ),
    name: 'undo',
  },
  // A press on a button keeps the keyboard in the field, so the next letters follow the caret.
  // The new text paints the window at once in the bar (`CellEditing.typeInBar`). The cell editor
  // takes it as typed text, and leaves the paint to the next frame (`CellEditing.attach`).
  ...(
    [
      ['offer-hide', 'hide', HIDDEN, FREE],
      ['offer-take', 'take', TAKEN, painted(1)],
    ] as const
  ).flatMap(([subject, name, seen, cost]) => {
    const pressed = { ...seen, taken: true, offered: false, next: `${seen.text}*2`, cost };
    return [
      ...both(
        subject,
        'offer.press',
        button(name),
        { ...pressed, focus: 'bar' },
        { ...NO_EDIT, offered: false, next: null },
        `bar|${name}`
      ),
      {
        ...edits(
          subject,
          'offer.press',
          button(name),
          { ...pressed, focus: 'cell', cost: FREE },
          `cell|${name}`
        ),
        name: 'cell',
      },
    ];
  }),
];

/**
 * The calls of the two key handlers of the offer that name no key in the source. `swap` types the
 * formula with two places, which has no offer. In `composing`, it sends the key with no input method.
 */
const GUARDS: readonly Row[] = (
  [
    // The key adds exactly the characters that the offer shows.
    ['offer-fix', 'two-marks', `bar|Mod+Enter|${OPEN_CALLS}`, 'offerFix', OPEN_CALLS, '))'],
    ['offer-fix', 'one-mark', 'cell|Mod+Enter', 'offerFix', OPEN_CALL, ')'],
    // The key stops at the offer: the field does not also commit the formula.
    ['offer-stop', 'no-commit', 'cell|Mod+Enter', 'offerStop', OPEN_CALL, ')'],
    // The key stops at the offer: the field does not also cancel the edit.
    ['offer-stop', 'no-cancel-bar', 'bar|Escape', 'offerStop', OPEN_CALL, ''],
    ['offer-stop', 'no-cancel-cell', 'cell|Escape', 'offerStop', OPEN_CALL, ''],
  ] as const
)
  .map(([subject, name, arg, cut, text, marks]): Omit<Row, 'state' | 'faults'> => ({
    subject,
    name,
    body: 'offer.keys',
    arg,
    watched: KEYS,
    cut: cut satisfies Cut,
    expected: { steps: [[true, text + marks, false]], editing: true, cell: 'D2', writes: 0 },
  }))
  .concat(
    // The input method keeps its Enter, and the offer stays for the next one.
    ['bar', 'cell'].map((field) => ({
      subject: 'offer-key',
      name: `composing-${field}`,
      body: 'offer.composing',
      arg: field,
      watched: KEYS,
      cut: 'offerKey' as const,
      expected: {
        steps: [
          [false, OPEN_CALL, true],
          [true, CLOSED_CALL, false],
        ],
        editing: true,
        writes: 0,
      },
    }))
  )
  .map((r) => ({ ...r, state: 'active', faults: ['deaf', 'swap', 'cut'] }));

/** The checks of the offer in each adapter host. */
export const OFFER: readonly Row[] = [...ROUTES, ...GUARDS];

/**
 * The core checks of the three listeners. `offers` counts the offers before and after the input.
 *
 * `live` counts the key listeners: one for the cell editor and one for the formula bar.
 *
 * A button has one listener for its whole life, and no code removes it: the button goes with its
 * offer. So `added` counts the listeners that were added, and `keep` has nothing to keep. After the
 * editor closes, the old button still hears a click, and the click does nothing. `swap` leaves the
 * editor open there.
 */
export const OFFER_CORE: readonly Row[] = [
  ...(
    [
      ['active', 'hides', { draft: OPEN_CALL, offers: [1, 0], live: 2, cost: FREE }, ['deaf']],
      // With no offer, the same key cancels the edit.
      ['inactive', 'two-places', { draft: null, offers: [0, 0], live: 2, writes: 0 }, ['swap']],
      ['reopened', 'surface', { draft: OPEN_CALL, offers: [1, 0], live: 2 }, ['deaf', 'keep']],
      ['disposed', 'editor', { live: [2, 0], heard: 0, layers: 0 }, ['keep']],
    ] as const
  ).map(([state, name, expected, faults]) => ({
    subject: 'offer-listen',
    state,
    name,
    body: `offer-listen.${state}`,
    watched: KEYS,
    expected,
    faults,
  })),
  ...(
    [
      ['offer-take-click', 'take', CLOSED_CALL, painted(1)],
      ['offer-hide-click', 'hide', OPEN_CALL, FREE],
    ] as const
  ).flatMap(([subject, arg, draft, cost]) =>
    (
      [
        ['active', 'click', { draft, offers: [1, 0], added: 1, heard: 1, cost }, ['deaf']],
        [
          'inactive',
          'two-places',
          { draft: TWO_PLACES, offers: [0, 0], added: 0, heard: 0, writes: 0 },
          ['swap'],
        ],
        // The next refused Enter makes a new offer with new buttons. One click runs one listener.
        ['reopened', 'offer', { draft, offers: [1, 0], added: 2, heard: 1, writes: 0 }, ['deaf']],
        ['disposed', 'editor', { draft: null, offers: [1, 0], heard: 1, writes: 0 }, ['swap']],
      ] as const
    ).map(([state, name, expected, faults]) => ({
      subject,
      state,
      name,
      body: `offer-click.${state}`,
      arg,
      watched: button(arg),
      expected,
      faults,
    }))
  ),
];
