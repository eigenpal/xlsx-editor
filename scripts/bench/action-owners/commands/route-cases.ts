// The route cases of the command checks: each runs in a real mounted adapter root
// (`page/routes-*.ts`) in a headless browser (`browser-checks.ts`), with the real keyboard and
// pointer. A case lists its steps and the state that it must read at the end. A step with `as`
// records its result token under that name, and `<as>.ok` says whether the request succeeded.
// Every case also requires a mounted editor and no page error.
//
// The case lists: `clipboard-cases.ts` (Cut, Copy and Paste), `slot-cases.ts` (the other slots
// that the command boundary changed), `cell-editor-cases.ts` (the composition and the close of
// the cell editor), `destroy-cases.ts` (the destroy of the editor), `key-cases.ts` (the grid
// keys), and the grid event below.
// `changes` counts the root's change callbacks after the `reset` step.

import type { SubjectState } from '../../action-inventory/index.ts';
import type { Observation } from './evidence.ts';
import type { RouteChrome, Step } from './page/routes-probe.ts';
import type { PageAdapter, SubjectKey } from './subjects.ts';

export type RouteStep = Step & { readonly as?: string };

export interface RouteCase {
  /** The check ID after `commands.<adapter>.`. */
  readonly name: string;
  /** The subject for each adapter that runs the case. */
  readonly subjects: Partial<Record<PageAdapter, SubjectKey>>;
  readonly state: SubjectState;
  readonly role: 'positive' | 'control';
  readonly expected: string;
  readonly mode: 'edit' | 'view';
  /** The route that the page mounts (`page/routes-probe.ts`), if any. */
  readonly chrome?: RouteChrome;
  /** The workbook that the page opens: `first` when absent (`evidence.ts`). */
  readonly book?: 'first' | 'pair' | 'frozen';
  /** Let the browser paint the loading state before this picked file resolves. */
  readonly paintWhileOpening?: boolean;
  readonly steps: readonly RouteStep[];
  readonly want: Observation;
}

/** A DOM event of the grid surface in a mounted root: one event, one command, one change. */
export const GRID_CASES: readonly RouteCase[] = [
  {
    name: 'grid.event-one-change',
    subjects: { react: 'gridDynamic', vue: 'gridDynamic' },
    state: 'active',
    role: 'positive',
    expected: 'event-one-change',
    mode: 'edit',
    // Enter in the open cell editor commits the edit and moves down: one event of the surface,
    // one command, so the root hears one change of the settled state (`command-boundary.ts`).
    steps: [
      { k: 'focusGrid', as: 'focused' },
      { k: 'press', key: 'x' },
      { k: 'reset' },
      { k: 'press', key: 'Enter' },
    ],
    want: { focused: 'true', changes: 1, active: 'A2', editing: false },
  },
];
