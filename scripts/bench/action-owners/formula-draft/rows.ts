// The shape of one row of the adapter and core checks (`cases.ts`), and the rows that differ only in
// their state or in the sheet that shows.

import type { SubjectState } from '../../action-inventory/index.ts';
import type { Fault } from './cases.ts';
import type { Cut } from './cuts.ts';
import type { Watched } from './listeners.ts';

export const painted = (windows: number) => ({ writes: 0, indexBuilds: 0, windows });
export const FREE = painted(0);

export interface Row {
  readonly subject: string;
  readonly state: SubjectState;
  readonly name: string;
  readonly body: string;
  readonly arg?: string;
  readonly watched: Watched;
  readonly cut?: Cut;
  readonly expected: Readonly<Record<string, unknown>>;
  readonly faults: readonly Fault[];
}
export type Expected = Row['expected'];

export const inDraft = (type: string): Watched => ({ type, from: 'formula-draft.ts' });
export const inCell = (type: string): Watched => ({ type, from: 'cell-editor.ts' });
export const inField = (type: string): Watched => ({ type, from: 'formula-field.ts' });
export const inInk = (type: string): Watched => ({ type, from: 'formula-ink.ts' });
export const inMenu = (type: string): Watched => ({ type, from: 'formula-menu.ts' });

/** An editable check, which the listener decides, and a read-only one, which the mode decides. */
export const both = (
  subject: string,
  body: string,
  watched: Watched,
  editable: Expected,
  readOnly: Expected,
  arg = ''
): Row[] => {
  const row = { subject, name: body.split('.')[1]!, body, arg, watched };
  return [
    { ...row, state: 'editable', expected: editable, faults: ['deaf'] },
    { ...row, state: 'read-only', expected: readOnly, faults: ['swap'] },
  ];
};
export const edits = (
  subject: string,
  body: string,
  watched: Watched,
  expected: Expected,
  arg = ''
): Row => both(subject, body, watched, expected, {}, arg)[0]!;

/** The edit of D2 stays in the cell editor, and the bar stands in for it, while `T` shows. */
const AWAY = { sheet: 1, editing: true, focus: 'cell', standsIn: true };

export const other = (
  subject: string,
  body: string,
  watched: Watched,
  expected: Expected,
  arg = ''
): Row => ({
  ...edits(subject, body, watched, { ...expected, ...AWAY }, arg),
  name: 'other-sheet',
});

/** F1 hides the help of the active function and shows it again. The list and the draft stay. */
export const HELP_KEY: readonly Row[] = both(
  'f1',
  'key.help',
  inField('keydown'),
  {
    taken: true,
    reached: false,
    text: '=su',
    chosen: 'SUM',
    help: [true, false, true],
    cost: FREE,
  },
  {
    taken: false,
    reached: true,
    text: '',
    chosen: null,
    help: [false, false, false],
    cost: FREE,
  }
);

/** The same key as a guard of the draft. `swap` types a formula with no popup, so F1 has no use. */
export const HELP_GUARD = {
  subject: 'draft-guards',
  name: 'f1-help',
  body: 'draft.help',
  arg: '=su',
  watched: inField('keydown'),
  cut: 'help',
  expected: {
    sent: [
      [true, '=su'],
      [true, '=su'],
    ],
    help: [true, false, true],
    writes: 0,
  },
} as const;

/** A stored formula keeps its marks after blur. Canceling a new formula clears them. */
export function textMovement(arg: 'scroll' | 'resize'): Omit<Row, 'state'>[] {
  const moved = ['translate(0px, 0px)', 'translate(-30px, 0px)'];
  const common = {
    subject: 'text-follow',
    arg,
    watched: inInk(arg),
    faults: ['deaf', 'keep'] as const,
  };
  return [
    { ...common, name: arg, body: 'text.scroll', expected: { moved, live: [1, 0] } },
    { ...common, name: 'stored-' + arg, body: 'text.stored', expected: { moved, live: [1, 1, 0] } },
  ];
}
