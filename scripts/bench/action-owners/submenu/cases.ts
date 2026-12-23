// The fixed checks of the submenus of the menu bar, with their expected observations. Every
// expected answer is written here before a run, from the documented behavior of a submenu row
// (`XlsxEditorMenuSubmenu`): a mouse hover opens it, the first press after hover keeps it and the
// next one closes it, a touch and a pen only press, Enter, Space and the arrow toward the end
// open it and move the focus into it, it closes with the focus on its row, and a row whose rows
// are all disabled stays closed.
//
// The workbook is one worksheet `S` (ECMA-376 Part 1, 18.2.19, `CT_Sheet`) with one row
// (18.3.1.73, `CT_Row`) of stored values (18.3.1.4, `CT_Cell`), built by the repository's fixture
// builder: the same bytes on every run.
//
// A state is `<open or closed> <focus>`. The focus is a slot, `row:<label>` for a submenu row,
// `grid`, `editor` for the open cell edit, or `other`.

import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Fault } from './faults.ts';
import { HOSTS, type Host, type Runtime } from './subjects.ts';

/** A1 holds this value, which Clear > Clear contents removes. */
export const A1 = '1';
export const DRAFT = 'draft';
/** The tops of a submenu row before and after it moves, in CSS pixels. */
export const ROW_TOP = 100;
export const MOVED_TOP = 60;
/** The label of the host submenu in Edit. Its zoom rows are enabled in view mode too. */
export const ZOOM = 'Zoom';

export function submenuBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });
}

/** What a run depends on beside the source. */
export const runInput = () => ({ A1, DRAFT, ROW_TOP, MOVED_TOP, ZOOM });

export type CoreFault = 'deaf' | 'keepListener';

export interface SubmenuCheck<F extends string = Fault> {
  readonly check: string;
  readonly runtime: Runtime;
  /** The key of the subject (`subjects.ts`). */
  readonly subject: string;
  readonly state: SubjectState;
  /** The body that runs the check, with its argument. */
  readonly body: string;
  readonly arg?: string;
  readonly expected: unknown;
  /** The faults that must change the outcome. */
  readonly faults: readonly F[];
}

type Row = Omit<SubmenuCheck, 'check' | 'runtime' | 'subject'>;

const EDITED = { menu: false, a1: '', focus: 'grid' };
const ZOOMED = { menu: false, zoomed: true, a1: A1 };
/** A disabled row: closed on every input, with a reason, and no edit. */
const refused = (focus: string, count: number) => ({
  states: Array(count).fill(`closed ${focus}`),
  reason: true,
  a1: A1,
});

const PRESS: readonly Row[] = [
  {
    state: 'editable',
    body: 'press.after-hover',
    expected: { states: ['open grid', 'open grid', 'closed grid', 'open grid'], ran: EDITED },
    faults: ['noPress', 'toggle'],
  },
  {
    state: 'editable',
    body: 'press.tap',
    expected: { states: ['open grid', 'closed grid', 'open grid'] },
    faults: ['noPress', 'anyPointer'],
  },
  {
    state: 'editable',
    body: 'press.closes-on-focus',
    expected: { states: ['open clear.contents', 'closed row:Clear'] },
    faults: ['noPress', 'keepFocus'],
  },
  {
    state: 'read-only',
    body: 'press.after-hover-view',
    expected: { states: ['open grid', 'open grid', 'closed grid', 'open grid'], ran: ZOOMED },
    faults: ['noPress', 'toggle'],
  },
  {
    state: 'read-only',
    body: 'press.refused',
    expected: refused('grid', 2),
    faults: ['anyState'],
  },
];

const ENTER: readonly Row[] = [
  {
    state: 'editable',
    body: 'enter.opens',
    expected: { state: 'open grid', rows: ['clear.contents', 'clear.formats', 'clear.all'] },
    faults: ['noEnter'],
  },
  {
    state: 'editable',
    body: 'enter.mouse-only',
    expected: { states: ['closed grid', 'open grid'] },
    faults: ['noEnter', 'anyPointer'],
  },
  {
    state: 'read-only',
    body: 'enter.opens-view',
    expected: { states: ['open grid'], ran: ZOOMED },
    faults: ['noEnter'],
  },
  {
    state: 'read-only',
    body: 'enter.refused',
    expected: refused('grid', 1),
    faults: ['anyState'],
  },
];

const LEAVE: readonly Row[] = [
  {
    state: 'editable',
    body: 'leave.focus-to-grid',
    arg: 'Clear',
    expected: {
      states: ['open clear.contents', 'closed row:Clear'],
      escaped: { menu: false, focus: 'grid' },
      cell: 'A2',
    },
    faults: ['noLeave', 'keepFocus'],
  },
  {
    state: 'editable',
    body: 'leave.focus-to-draft',
    expected: {
      states: ['open editor', 'open clear.contents', 'closed row:Clear'],
      escaped: { menu: false, focus: 'editor' },
      draft: DRAFT,
    },
    faults: ['noLeave', 'keepFocus'],
  },
  {
    state: 'editable',
    body: 'leave.mouse-only',
    expected: { states: ['open grid', 'open grid', 'closed grid'] },
    faults: ['noLeave', 'anyPointer'],
  },
  {
    state: 'read-only',
    body: 'leave.focus-to-grid',
    arg: ZOOM,
    expected: {
      states: ['open view.zoomIn', `closed row:${ZOOM}`],
      escaped: { menu: false, focus: 'grid' },
      cell: 'A2',
    },
    faults: ['noLeave', 'keepFocus'],
  },
];

/** The checks of one key: `show` from a closed panel, `into` a panel that hover opened. */
function keyRows(arg: string, states: readonly [SubjectState, SubjectState], more: Fault[] = []) {
  const [edit, view] = states;
  const show: Row[] = [
    {
      state: edit,
      body: 'key.opens',
      arg,
      expected: {
        states: ['closed row:Clear', 'open clear.contents', 'open clear.formats'],
        taken: true,
      },
      faults: ['noKey', ...more],
    },
    {
      state: edit,
      body: 'key.then-press',
      arg,
      expected: {
        // A key keeps what hover opened as it is, so the next press keeps it.
        hovered: ['open clear.contents', 'open clear.contents', 'closed row:Clear'],
        alone: ['open clear.contents', 'closed row:Clear'],
      },
      faults: ['noKey', 'keyHolds'],
    },
    {
      state: view,
      body: 'key.opens-view',
      arg,
      expected: { states: [`closed row:${ZOOM}`, 'open view.zoomIn'], taken: true, ran: ZOOMED },
      faults: ['noKey', ...more],
    },
    {
      state: view,
      body: 'key.refused',
      arg,
      expected: { ...refused('row:Clear', 2), taken: true },
      faults: ['anyState'],
    },
  ];
  const into = (state: SubjectState, body: string, label: string, first: string): Row => ({
    state,
    body,
    arg,
    expected: {
      states: [
        `open row:${label}`,
        `open ${first}`,
        `closed row:${label}`,
        // A later hover moves no focus.
        `open row:${label}`,
      ],
      taken: true,
    },
    faults: ['noKey', 'hoverKey', ...more],
  });
  return {
    show,
    into: [
      into(edit, 'key.enters', 'Clear', 'clear.contents'),
      into(view, 'key.enters-view', ZOOM, 'view.zoomIn'),
    ],
  };
}

const PLACEMENT: readonly Row[] = [
  {
    state: 'active',
    body: 'placement.follows',
    expected: { tops: [`${ROW_TOP - 5}px`, `${MOVED_TOP - 5}px`], watches: 1 },
    faults: ['earlyStop'],
  },
  {
    state: 'active',
    body: 'placement.one-submenu',
    expected: {
      first: ['open alignment.left', 'closed row:Alignment'],
      second: 'open row:Alignment',
      watches: 1,
    },
    faults: ['noClose', 'keepPlace'],
  },
  {
    state: 'disposed',
    body: 'placement.closed',
    expected: { live: 1, state: 'closed grid', tops: ['', ''], watches: 0 },
    faults: ['keepPlace'],
  },
  {
    state: 'disposed',
    body: 'placement.menu-closed',
    expected: { live: 1, menu: false, watches: -1, again: 'closed grid' },
    faults: ['keepPlace'],
  },
  {
    state: 'disposed',
    body: 'placement.unmounted',
    expected: { live: 1, bar: false, watches: -1, status: 'ready', cell: 'A2' },
    faults: ['keepPlace'],
  },
];

/** The state of the rows that the submenu row of one adapter reads while it renders. */
const ROWS: readonly Row[] = [
  {
    state: 'active',
    body: 'rows.follow-mode',
    expected: {
      reasons: [false, true, false],
      states: ['open grid', 'closed grid', 'open grid'],
      read: true,
    },
    faults: ['anyState'],
  },
  {
    state: 'inactive',
    body: 'rows.menu-closed',
    expected: { reads: 0, reason: true, state: 'closed grid' },
    faults: ['keepOpen', 'anyState'],
  },
];

/** The checks of one adapter host. */
export function hostChecks(host: Host): SubmenuCheck[] {
  const out: SubmenuCheck[] = [];
  const add = (subject: string, rows: readonly Row[], tag = '') => {
    for (const r of rows)
      out.push({
        ...r,
        check: `submenu.${host}.${subject}.${r.state}.${r.body.split('.')[1]}${tag}`.toLowerCase(),
        runtime: host,
        subject,
      });
  };
  add('press', PRESS);
  add('enter', ENTER);
  add('leave', LEAVE);
  for (const [name, key] of [
    ['Enter', 'Enter'],
    ['Space', ' '],
  ] as const) {
    const rows = keyRows(key, ['editable', 'read-only']);
    add(`${name}.show`, rows.show);
    add(`${name}.into`, rows.into);
  }
  const ltr = keyRows('ArrowRight', ['active', 'active']);
  add('Arrow.show', ltr.show, '-ltr');
  add('Arrow.into', ltr.into, '-ltr');
  // Right to left, the other arrow opens and enters. What follows does not read the direction.
  const rtl = keyRows('ArrowLeft', ['active', 'active'], ['ltrKey']);
  add('Arrow.show', rtl.show.slice(0, 1), '-rtl');
  add('Arrow.into', rtl.into.slice(0, 1), '-rtl');
  add('placement', PLACEMENT);
  if (host === 'vue') add('rows', ROWS);
  return out;
}

type CoreRow = Omit<SubmenuCheck<CoreFault>, 'check' | 'runtime' | 'subject'>;

const at = (top: number) => `${top - 5}px`;
/**
 * The checks of the two listeners of `placeMenuPanel`: the resize of the window and the scroll of
 * the panel that holds the row. `reads` counts the measures of the row that the event causes.
 */
const LISTENER: readonly CoreRow[] = [
  {
    state: 'active',
    body: 'follows',
    expected: { tops: [at(ROW_TOP), at(MOVED_TOP)], live: 1 },
    faults: ['deaf'],
  },
  {
    // The second submenu of a panel closes the first one, which then follows nothing.
    state: 'active',
    body: 'replaced',
    expected: { closed: ['first'], first: '', second: at(MOVED_TOP), live: 1 },
    faults: ['deaf', 'keepListener'],
  },
  {
    state: 'inactive',
    body: 'hidden',
    expected: { hidden: { reads: 0, top: at(ROW_TOP) }, shown: at(MOVED_TOP) },
    faults: ['deaf'],
  },
  {
    state: 'reopened',
    body: 'again',
    expected: { closed: '', tops: [at(ROW_TOP), at(MOVED_TOP)], live: 1 },
    faults: ['deaf', 'keepListener'],
  },
  {
    state: 'disposed',
    body: 'stopped',
    expected: { live: [1, 0], reads: 0, top: '' },
    faults: ['deaf', 'keepListener'],
  },
  {
    // A nested submenu closes with the submenu that holds it.
    state: 'disposed',
    body: 'nested',
    expected: { closed: ['first', 'nested'], live: 0, reads: 0 },
    faults: ['keepListener'],
  },
];

export const coreChecks = (): SubmenuCheck<CoreFault>[] =>
  ['resize', 'scroll'].flatMap((subject) =>
    LISTENER.map((r) => ({
      ...r,
      check: `submenu.core.${subject}.${r.state}.${r.body}`,
      runtime: 'core' as const,
      subject,
    }))
  );

/** Every check, for the tests. */
export const allChecks = (): SubmenuCheck<string>[] => [
  ...coreChecks(),
  ...HOSTS.flatMap(hostChecks),
];
