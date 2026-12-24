// A range is a proposal. Only the current button or a fresh Tab inserts it into
// the draft. A held Tab must not commit it. The two inputs are E2 and E3.

import { both, inMenu, inField, type Row } from './rows.ts';

const applied = {
  before: true,
  text: '=SUM(E2:E3)',
  cell: 'E4',
  editing: true,
  focus: 'bar',
  writes: 0,
  indexBuilds: 0,
};
const closed = { before: false, text: null, editing: false, writes: 0, indexBuilds: 0 };
const keys = inField('keydown');

const inserted = { ...applied, text: '=B4*C4', after: false };
const hidden = { ...inserted, text: '=' };
const ignored = { ...closed, after: false };

export const RANGE_CHOICES: readonly Row[] = [
  ...both(
    'range-tab',
    'column.sum',
    keys,
    { ...applied, after: false, steps: [true, true] },
    ignored
  ),
  ...both('row-click', 'column.press', inMenu('click'), { ...applied, after: false }, ignored),
  ...both('range-tab', 'column.tab', keys, { ...inserted, steps: [true, true] }, ignored),
  ...both('row-click', 'column.click', inMenu('click'), inserted, ignored).map((row) => ({
    ...row,
    name: 'insert-formula',
  })),
  ...both('row-click', 'column.hide', inMenu('click'), hidden, ignored).map((row) => ({
    ...row,
    name: 'dismiss-formula',
  })),
  {
    subject: 'escape-guards',
    name: 'dismiss-formula',
    state: 'active',
    body: 'column.escape',
    watched: keys,
    expected: { ...hidden, steps: [true] },
    cut: 'dismissColumn',
    faults: ['deaf', 'swap', 'cut'],
  },
  ...both('row-click', 'row.amounts', inMenu('click'), applied, closed),
  ...both('range-tab', 'row.insert', keys, { ...applied, steps: [true] }, closed),
  ...both('range-held', 'row.held', keys, { ...applied, steps: [true, true] }, closed),
  {
    subject: 'draft-guards',
    name: 'range-tab',
    state: 'active',
    body: 'row.insert',
    watched: keys,
    expected: { ...applied, steps: [true] },
    cut: 'insertRange',
    faults: ['deaf', 'swap', 'cut'],
  },
];

const reads = { type: '', from: '' };

/** A new amount extends the proposal. A hidden amount withholds the whole proposal. */
export const RANGE_READS: readonly Row[] = [
  {
    subject: 'column-lines',
    state: 'active',
    name: 'visible',
    body: 'column-lines.active',
    watched: reads,
    expected: { range: '=B4*C4', checked: true, writes: 0, indexBuilds: 0 },
    faults: ['blind'],
  },
  {
    subject: 'column-index',
    state: 'active',
    name: 'revision',
    body: 'column-index.active',
    watched: reads,
    expected: { ranges: ['=B4*C4', null], indexBuilds: 0, writes: 0 },
    faults: ['swap'],
  },
  {
    subject: 'range-lines',
    state: 'active',
    name: 'visible',
    body: 'range-lines.active',
    watched: reads,
    expected: { range: 'E2:E3', checked: true, writes: 0, indexBuilds: 0 },
    faults: ['blind'],
  },
  {
    subject: 'range-index',
    state: 'active',
    name: 'revision',
    body: 'range-index.active',
    watched: reads,
    expected: { ranges: ['E2:E3', 'E1:E3'], indexBuilds: 0, writes: 0 },
    faults: ['swap'],
  },
];
