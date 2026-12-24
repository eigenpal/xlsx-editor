// The checks of the repeated references of an open formula (`formula-repeats.ts`), and of Control+E,
// the other key of F2. The expected answers come from the documented behavior:
//
// - Shift+F2 and Control+Shift+E choose the references that are the same as the selected one. One
//   press then changes all of them. Without the key, the press changes the selected one alone.
// - Escape puts the formula of the start back, and keeps the edit open.
// - Control+E does what F2 does in a formula. In other text the key stays with the browser.
// - In view mode the field takes no text, so no key acts.
//
// The formula is an open edit of D2 (`x:f`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40). Each check
// has the faults of `cases.ts`.

import { both, FREE, inCell, inField, type Row } from './rows.ts';

const TYPED = '=B1*C1+B1';
const CHOSEN = {
  sent: [[true, TYPED]],
  asked: FREE,
  picked: '=B3*C1+B3',
  editing: true,
  cell: 'D2',
  focus: 'bar',
  writes: 0,
};
/** A press in view mode selects B3, whose value is 3. */
const VIEWED = {
  sent: [[false, '']],
  asked: FREE,
  picked: '3',
  editing: false,
  cell: 'B3',
  focus: 'grid',
  writes: 0,
};

/** The arrow of an edit commits, moves the caret after the key, and commits after it again. */
const SWITCHED = (text: string) => ({
  sent: [
    [true, text],
    [false, text],
    [true, text],
    [true, null],
  ],
  cell: 'E2',
  writes: 1,
});

export const REPEAT_KEYS: readonly Row[] = [
  ...both('repeats-f2', 'repeat.pick', inField('keydown'), CHOSEN, VIEWED, 'Shift+F2'),
  ...both('repeats-e', 'repeat.pick', inField('keydown'), CHOSEN, VIEWED, 'Control+Shift+E'),
  ...both(
    'repeats-stop',
    'repeat.stop',
    inField('keydown'),
    { picked: '=B3*C1+B3', taken: true, text: TYPED, caret: [1, 3], editing: true, focus: 'bar' },
    { picked: '3', taken: true, text: '3', editing: false, focus: 'grid' }
  ),
  // After the first Escape no hint can take the next one. The second cancels the entire edit.
  ...both(
    'release-help',
    'repeat.release',
    inField('keydown'),
    {
      picked: '=SUM(B2:C4',
      taken: true,
      draft: '=SUM(',
      editing: true,
      help: false,
      canceled: true,
      writes: 0,
    },
    { editing: false, help: false, canceled: false, writes: 0 }
  ),
  ...both(
    'switch-e',
    'repeat.switch',
    inField('keydown'),
    {
      sent: [
        [true, '=SUM(C2'],
        [true, '=SUM(C2'],
        [false, '=SUM(C2'],
        [true, '=SUM(C2'],
        [true, '=SUM(C3'],
      ],
      editing: true,
      writes: 0,
    },
    { sent: Array(5).fill([false, '']), editing: false, writes: 0 }
  ),
  // In view mode the keys go to the grid: no edit opens, and the arrow moves the active cell.
  ...both(
    'cell-f2',
    'repeat.cell',
    inCell('keydown'),
    SWITCHED('12'),
    { cell: 'F2', editing: false, writes: 0 },
    '12,F2'
  ),
  ...both(
    'cell-e',
    'repeat.cell',
    inCell('keydown'),
    SWITCHED('=1'),
    { cell: 'F2', editing: false, writes: 0 },
    '=1,Control+e'
  ),
];

export const REPEAT_GUARDS: readonly Row[] = (
  [
    // `swap` adds Alt, which can type a character.
    {
      subject: 'formula-keys',
      name: 'choose',
      body: 'repeat.pick',
      arg: 'Shift+F2',
      watched: inField('keydown'),
      cut: 'chooseRepeats',
      expected: { sent: [[true, TYPED]], picked: '=B3*C1+B3', writes: 0 },
    },
    {
      subject: 'formula-keys',
      name: 'switch',
      body: 'repeat.switch',
      watched: inField('keydown'),
      cut: 'switchArrows',
      expected: {
        sent: [
          [true, '=SUM(C2'],
          [true, '=SUM(C2'],
          [false, '=SUM(C2'],
          [true, '=SUM(C2'],
          [true, '=SUM(C3'],
        ],
        writes: 0,
      },
    },
    // `swap` presses with no choice before, so Escape cancels the edit.
    {
      subject: 'draft-guards',
      name: 'stop-repeats',
      body: 'repeat.stop',
      watched: inField('keydown'),
      cut: 'escapePick',
      expected: { picked: '=B3*C1+B3', taken: true, draft: TYPED, editing: true },
    },
    // In the stored formula =SUM(B1:B2)*2, F2 marks B1:B2. Holding F2 keeps it.
    // The arrow starts at B1. `swap` puts the caret in the name SUM.
    {
      subject: 'draft-guards',
      name: 'stored-caret',
      body: 'draft.reference',
      watched: inField('keydown'),
      cut: 'pickArrow',
      expected: {
        sent: [
          [true, null],
          [true, null],
          [true, '=SUM(C1)*2'],
        ],
        selected: 'B1:B2',
        cell: 'D1',
        writes: 0,
      },
    },
    {
      subject: 'escape-guards',
      name: 'released',
      body: 'repeat.release',
      watched: inField('keydown'),
      cut: 'keepRange',
      expected: { picked: '=SUM(B2:C4', taken: true, draft: '=SUM(', editing: true, writes: 0 },
    },
    {
      subject: 'formula-keys',
      name: 'visit',
      body: 'repeat.visit',
      watched: inField('keydown'),
      cut: 'visitSheet',
      expected: { taken: true, draft: '=SUM(', sheet: 1, writes: 0 },
    },
    {
      subject: 'escape-guards',
      name: 'stop-repeats',
      body: 'repeat.stop',
      watched: inField('keydown'),
      cut: 'stopRepeats',
      expected: { picked: '=B3*C1+B3', taken: true, draft: TYPED, editing: true },
    },
    // Control+E in a value is a key of the browser, so the next arrow key still commits. `swap`
    // types a formula.
    {
      subject: 'cell-guards',
      name: 'plain-e',
      body: 'repeat.plain',
      watched: inCell('keydown'),
      cut: 'formulaOnly',
      expected: {
        sent: [
          [false, '12'],
          [true, null],
        ],
        cell: 'E2',
        writes: 1,
      },
    },
  ] as readonly Omit<Row, 'state' | 'faults'>[]
).map((r) => ({ ...r, state: 'active', faults: ['deaf', 'swap', 'cut'] }));
